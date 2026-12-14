'######################################################################
'#  HOJA 2 - CONFIGURADOR DE PIEZAS DEL TABLERO (E-PANEL)
'#
'#  QUE HACE ESTA HOJA
'#  En esta hoja el usuario arma un tablero electrico eligiendo opciones
'#  en listas desplegables (combos). Cuando elige algo en una lista, las
'#  listas siguientes se llenan SOLO con las opciones que tienen sentido
'#  (ejemplo: si elige un interruptor NSX630, solo aparecen corrientes de
'#  400A o 630A). Al final, un boton arma un CODIGO con lo elegido y
'#  copia el dibujo que corresponde a ese codigo en la hoja DISENO.
'#
'#  EL ARCHIVO ESTA ORGANIZADO EN 3 PARTES
'#   1) LISTAS QUE DEPENDEN UNA DE OTRA (eventos "_Change"):
'#      se ejecutan solas cada vez que el usuario cambia una lista.
'#   2) Worksheet_Activate: se ejecuta solo al entrar a esta hoja y
'#      carga las primeras listas de cada menu.
'#   3) BOTONES (Envolventes, UnidadesFuncionales, DPS, ...): arman el
'#      codigo del dibujo y lo copian a la hoja DISENO.
'#
'#  PALABRAS QUE SE REPITEN
'#   - Combo / lista desplegable: control de Excel (ActiveX) donde se
'#     elige una opcion. Ej: TipoUF, FrameUF, MedidaUF.
'#   - Me.OLEObjects("Nombre").Object: forma de "agarrar" un combo de
'#     esta hoja por su nombre para leerlo o llenarlo.
'#   - .Clear = vacia la lista.   .AddItem "x" = agrega la opcion x.
'#   - .Value = lo que el usuario tiene elegido en la lista.
'#   - "If .ListCount = 1 Then .ListIndex = 0": si la lista quedo con una
'#     sola opcion, la deja elegida automaticamente.
'#   - UF = Unidad Funcional (cajon/modulo del tablero donde va un equipo).
'#   - Frame = modelo / tamano del interruptor (EZC100, NSX250, GoPact400...).
'#   - Tipos de UF: SFI = Frontal Interno, SFC = Frontal Compacto,
'#     SIA = Integral Abatible, SFA = Fijo Atornillado, SIC = Placa de Control.
'#   - Medida / Ancho: ancho del modulo en milimetros (400, 720, 1120).
'#   - "u" (1u, 5u, 12u...): unidades de altura del modulo.
'#   - IP: grado de proteccion del tablero (se lee de la celda A4).
'#   - MenuUnidades: guarda que linea de producto eligio el usuario en el
'#     menu de inicio (lo define Modulo3):
'#        "Opcion0" = linea TB  (equipos pequenos)
'#        "Opcion1" = linea TC  (equipos medianos)
'#        "Opcion2" = linea TM  (equipos grandes, hasta 4000A)
'#     Segun esta opcion se muestran mas o menos equipos en las listas.
'######################################################################

'========================== DISENO TREN =======================
' Variables que guardan datos generales del tablero. Se leen de las
' celdas A1, A2, A4 y A5 de esta hoja en la rutina Extraer_datos.
'   Altura      -> alturas posibles del tablero (celda A1)
'   Ancho       -> anchos posibles del tablero (celda A2)
'   IP          -> grado de proteccion (celda A4). Ej: "30"
'   AnchoLISAS  -> anchos posibles de las unidades lisas (celda A5)
'   Profundidad y Color estan declaradas pero hoy no se usan aqui.
Public Altura as string
Public Ancho as string, AnchoLISAS as string
Public Profundidad as string
Public IP as string, Color as string 
'======================================================================
'  UNIDAD FUNCIONAL (UF) - Cascada de combos ActiveX de la hoja
'
'      TipoUF --> FrameUF --+--> MedidaUF --> OrientacionUF
'                           +--> CorrienteUF
'  La ORIENTACION depende de TipoUF + FrameUF + MEDIDA
'  REGLA NUEVA: si MedidaUF = "400" -> OrientacionUF = "Vertical"
'======================================================================
    ' mbCargando es un "semaforo" (verdadero/falso).
    ' Cuando el codigo llena una lista, Excel cree que el usuario la cambio
    ' y dispara otra vez los eventos. Para evitar que se llamen unos a otros
    ' sin control, antes de llenar se pone mbCargando = True y cada evento
    ' revisa: "si estoy cargando, no hago nada" (If mbCargando Then Exit Sub).
    Private mbCargando As Boolean          'evita eventos en cascada
    '---------------------------------------------------------------- EVENTOS
    '----------------------------------------------------------------------
    ' EVENTO: el usuario cambia el TIPO de unidad funcional (SFI, SFC, SIA, SFA).
    ' 1. Vuelve a llenar la lista de Frames (interruptores) permitidos.
    ' 2. Luego reconstruye Medida, Corriente, Orientacion, Funcionalidad
    '    y Conexion, porque todas dependen del tipo.
    ' Nota: si ocurre un error, salta a 'Fin' para apagar el semaforo y
    ' no dejar la hoja bloqueada.
    '----------------------------------------------------------------------
    Private Sub TipoUF_Change()
        If mbCargando Then Exit Sub
        On Error GoTo Fin
        mbCargando = True
        LlenarFrame
    Fin:
        mbCargando = False
        RecargarDesdeFrame                 'reconstruye Medida, Corriente y Orientacion
    End Sub

    '----------------------------------------------------------------------
    ' EVENTO: el usuario cambia el FRAME (modelo de interruptor).
    ' Reconstruye Medida, Corriente y lo que sigue, y llena el tipo de Mando.
    '----------------------------------------------------------------------
    Private Sub FrameUF_Change()
        If mbCargando Then Exit Sub
        RecargarDesdeFrame
        LlenarMando
    End Sub
    '----------------------------------------------------------------------
    ' EVENTO: el usuario cambia la MEDIDA (400 / 720 / 1120 mm).
    ' Reconstruye Orientacion, Funcionalidad y Conexion.
    '----------------------------------------------------------------------
    Private Sub MedidaUF_Change()
        If mbCargando Then Exit Sub
        RecargarDesdeMedida
    End Sub
    '------------------------------------------------------------ ORQUESTADOR
    '----------------------------------------------------------------------
    ' Rutina de apoyo: llena Medida y Corriente segun el frame elegido y
    ' despues sigue la cadena llamando a RecargarDesdeMedida.
    '----------------------------------------------------------------------
    Private Sub RecargarDesdeFrame()
        On Error GoTo Fin
        mbCargando = True
        LlenarMedida
        LlenarCorriente
    Fin:
        mbCargando = False
        RecargarDesdeMedida                'antes llamaba solo a LlenarOrientacion
    End Sub
    '----------------------------------------------------------------------
    ' EVENTO: el usuario cambia la ORIENTACION (Horizontal, Vertical, ...).
    ' Vuelve a llenar Funcionalidad (Carga / Totalizador) y Conexion.
    '----------------------------------------------------------------------
    Private Sub OrientacionUF_Change()
            If mbCargando Then Exit Sub
            On Error GoTo Fin
            mbCargando = True
            LlenarFuncionalidad
        Fin:
            mbCargando = False
            LlenarConexion
    End Sub
    '----------------------------------------------------------------------
    ' EVENTO: el usuario cambia la FUNCIONALIDAD (Carga / Totalizador).
    ' Solo hay que volver a llenar la Conexion (Derecha / Izquierda / Superior).
    '----------------------------------------------------------------------
    Private Sub FuncionalidadUF_Change()   'CORREGIDO: tu stub se llamaba solo "FuncionalidadUF"
        If mbCargando Then Exit Sub
        LlenarConexion
    End Sub
    '----------------------------------------------------------------------
    ' Rutina de apoyo: llena Orientacion y Funcionalidad y por ultimo Conexion.
    ' Es el ultimo eslabon de la cadena de listas de la Unidad Funcional.
    '----------------------------------------------------------------------
    Private Sub RecargarDesdeMedida()
            On Error GoTo Fin
            mbCargando = True
            LlenarOrientacion
            LlenarFuncionalidad
        Fin:
            mbCargando = False
            LlenarConexion
    End Sub
    '--------------------------------------------------------------- UTILIDADES
    '----------------------------------------------------------------------
    ' AYUDA: devuelve el combo de esta hoja que tiene el nombre indicado.
    ' Ej: Cbo("FrameUF") es la lista desplegable de Frames.
    ' Sirve para escribir menos: Cbo("X") en vez de Me.OLEObjects("X").Object
    '----------------------------------------------------------------------
    Private Function Cbo(ByVal sNombre As String) As Object
        Set Cbo = Me.OLEObjects(sNombre).Object
    End Function

    ' El "& """"" evita el error 94 (uso invalido de Null) con el combo vacio.
    '----------------------------------------------------------------------
    ' AYUDA: devuelve el texto elegido en un combo, sin espacios sobrantes.
    ' Si el combo esta vacio devuelve "" (texto vacio) en vez de dar error.
    '----------------------------------------------------------------------
    Private Function Txt(ByVal sNombre As String) As String
        Txt = Trim$(Cbo(sNombre).Value & "")
    End Function

    ' AJUSTE: MenuUnidades no se puede leer suelto con Option Explicit.
    '   - Si es un nombre definido o celda -> deje esta version.
    '   - Si es una variable Public de un modulo -> use: MenuActivo = MenuUnidades
    '   - Si es otro combo ActiveX de la hoja  -> use: MenuActivo = Txt("MenuUnidades")
    '----------------------------------------------------------------------
    ' AYUDA (hoy no se usa): leeria la opcion de menu desde un nombre
    ' definido del libro. El codigo actual usa directamente MenuUnidades.
    '----------------------------------------------------------------------
    Private Function MenuActivo() As String
        MenuActivo = Trim$(ThisWorkbook.Names("MenuUnidades").RefersToRange.Value & "")
    End Function
    '---------------------------------------------------------------- FRAME
    '----------------------------------------------------------------------
    ' LLENA LA LISTA DE FRAMES (interruptores) de la Unidad Funcional.
    ' Depende de dos cosas:
    '   - El tipo de UF elegido (SFI/SFC, SIA o SFA).
    '   - La linea de producto (MenuUnidades: Opcion0, Opcion1, Opcion2).
    ' Las lineas mas grandes (Opcion2) ofrecen interruptores mas grandes
    ' (NS800, NW, MTZ, MVS). Para agregar o quitar un interruptor de una
    ' linea, basta con agregar o borrar la linea .AddItem correspondiente.
    '----------------------------------------------------------------------
    Private Sub LlenarFrame()
        Dim sTipo As String
        sTipo = Txt("TipoUF")

        With Cbo("FrameUF")
        .Clear
        Select Case sTipo
            Case "SFI - Frontal Interno", "SFC - Frontal Compacto"
                If MenuUnidades = "Opcion0" Then
                    .AddItem "MiniBreaker"
                    .AddItem "MiniBreaker_ONKA"
                    .AddItem "EZC100"
                    .AddItem "EZC250"
                    .AddItem "EZC630"
                    .AddItem "CVS250"
                    .AddItem "CVS630"
                    .AddItem "NSX100"
                    .AddItem "NSX250"
                    .AddItem "NSX630"
                elseIf MenuUnidades = "Opcion1" Then
                    .AddItem "MiniBreaker"
                    .AddItem "MiniBreaker_ONKA"
                    .AddItem "EZC100"
                    .AddItem "EZC250"
                    .AddItem "EZC630"
                    .AddItem "CVS250"
                    .AddItem "CVS630"
                    .AddItem "NSX100"
                    .AddItem "NSX250"
                    .AddItem "NSX630"
                    .AddItem "NS800_1250"
                    .AddItem "GoPact100"
                    .AddItem "GoPact150"
                    .AddItem "GoPact200"
                    .AddItem "GoPact250"
                    .AddItem "GoPact400"
                    .AddItem "GoPact800"
                ElseIf MenuUnidades = "Opcion2" Then
                    .AddItem "EZC250"
                    .AddItem "EZC630"
                    .AddItem "CVS250"
                    .AddItem "CVS630"
                    .AddItem "NSX100"
                    .AddItem "NSX250"
                    .AddItem "NSX630"
                    .AddItem "NS800_1250"
                    .AddItem "NS800_1600"
                    .AddItem "GoPact150"
                    .AddItem "GoPact200"
                    .AddItem "GoPact250"
                    .AddItem "GoPact400"
                    .AddItem "GoPact800"
                    .AddItem "NWFIJO"
                    .AddItem "NWEXTRAIBLE"
                    .AddItem "MTZFIJO"
                    .AddItem "MTZEXTRAIBLE"
                    .AddItem "MVSFIJO"
                    .AddItem "MVSEXTRAIBLE"
                End If
            Case "SIA - Integral Abatible"
                If MenuUnidades= "Opcion1" or MenuUnidades= "Opcion0" Then
                    .AddItem "EZC100"
                    .AddItem "EZC250"
                    .AddItem "CVS100"
                    .AddItem "CVS250"
                    .AddItem "CVS630"
                    .AddItem "NSX250"
                    .AddItem "NSX630"
                ElseIf MenuUnidades = "Opcion2" Then
                    .AddItem "EZC100"
                    .AddItem "EZC250"
                    .AddItem "CVS100"
                    .AddItem "CVS250"
                    .AddItem "CVS630"
                    .AddItem "NSX250"
                    .AddItem "NSX630"
                    .AddItem "NS800_1600"
                    .AddItem "NWFIJO"
                    .AddItem "NWEXTRAIBLE"
                    .AddItem "MTZFIJO"
                    .AddItem "MTZEXTRAIBLE"
                    .AddItem "MVSFIJO"
                    .AddItem "MVSEXTRAIBLE"
                End If
            case "SFA - Fijo Atornillado"
                If MenuUnidades= "Opcion1" or MenuUnidades= "Opcion0" Then
                    .AddItem "EZC100"
                    .AddItem "EZC250"
                    .AddItem "CVS100"
                    .AddItem "CVS250"
                    .AddItem "CVS630"
                    .AddItem "NSX250"
                    .AddItem "NSX630" 
                ElseIf MenuUnidades = "Opcion2" Then
                    .AddItem "EZC100"
                    .AddItem "EZC250"
                    .AddItem "CVS100"
                    .AddItem "CVS250"
                    .AddItem "CVS630"
                    .AddItem "NSX250"
                    .AddItem "NSX630"    
                    .AddItem "NS800_1600" 
                End If    
        End Select
        If .ListCount = 1 Then .ListIndex = 0
        End With
    End Sub
    '------------------------------------------------------------ MEDIDA (mm)
        '----------------------------------------------------------------------
        ' LLENA LA LISTA DE MEDIDAS (ancho del modulo en mm).
        '   SFI / SFC:  si el frame cabe en 400 mm -> 400 y 720
        '               si es NS800_1250          -> solo 400
        '               cualquier otro            -> solo 720
        '   SIA / SFA:  interruptores grandes (NW, MTZ, MVS) -> 720 y 1120
        '               el resto                            -> solo 720
        '----------------------------------------------------------------------
        Private Sub LlenarMedida()
            Dim sTipo As String, sFrame As String
            sTipo = Txt("TipoUF")
            sFrame = Txt("FrameUF")
            With Cbo("MedidaUF")
                .Clear
                If sFrame = "" Then Exit Sub
                Select Case sTipo
                    Case "SFI - Frontal Interno", "SFC - Frontal Compacto"
                        If Admite400(sFrame) Then
                            .AddItem "400"
                            .AddItem "720"
                        ElseIf sFrame = "NS800_1250" Then
                            .AddItem "400"
                        Else
                            .AddItem "720"
                        End If
                    Case "SIA - Integral Abatible", "SFA - Fijo Atornillado"
                        select case sFrame
                            case "NWFIJO", "NWEXTRAIBLE", "MTZFIJO", "MTZEXTRAIBLE", _
                                "MVSFIJO", "MVSEXTRAIBLE"
                                    .AddItem "720"  
                                    .AddItem "1120"  
                            case else
                                .AddItem "720"        
                        end select
                End Select
                If .ListCount = 1 Then .ListIndex = 0
            End With
        End Sub
    ' Unico lugar donde se define que frames caben en una UF de 400 mm.
    '----------------------------------------------------------------------
    ' Responde Verdadero si el frame cabe en un modulo de 400 mm.
    ' Es el UNICO lugar donde se define esa lista: si un interruptor nuevo
    ' cabe en 400 mm, se agrega aqui.
    '----------------------------------------------------------------------
    Private Function Admite400(ByVal sFrame As String) As Boolean
        Select Case sFrame
            Case "MiniBreaker","MiniBreaker_ONKA", _
                "EZC100", "EZC250", "EZC630", _
                "CVS100", "CVS250", "CVS630", _
                "NSX100", "NSX250", "NSX630", _
                "GoPact150", "GoPact200", "GoPact250", "GoPact400"',"NS800_1250"
                Admite400 = True
            Case Else
                'GoPact800, NS800_1600, NW / MTZ / MVS -> solo 720
                Admite400 = False
        End Select
    End Function
    '------------------------------------------------------------- CORRIENTE
    '----------------------------------------------------------------------
    ' LLENA LA LISTA DE CORRIENTES (amperios) segun el frame elegido.
    ' Cada interruptor solo trabaja en ciertos rangos de corriente.
    ' Ej: NSX630 -> 400A o 630A.   MiniBreaker -> 1-63A.
    '----------------------------------------------------------------------
    Private Sub LlenarCorriente()
        Dim sFrame As String
        sFrame = Txt("FrameUF")

        With Cbo("CorrienteUF")
            .Clear
            Select Case sFrame

                Case "MiniBreaker", "MiniBreaker_ONKA"
                    .AddItem "1-63A"

                Case "EZC100", "CVS100", "NSX100"
                    .AddItem "100A"

                Case "GoPact150", "GoPact100"
                    .AddItem "100A"
                    .AddItem "125A"
                    .AddItem "150A"

                Case "GoPact200"
                    .AddItem "200A"

                Case "EZC250", "CVS250", "NSX250", "GoPact250"
                    .AddItem "250A"

                Case "GoPact400"
                    .AddItem "400A"

                Case "EZC630", "CVS630", "NSX630"
                    .AddItem "400A"
                    .AddItem "630A"

                Case "GoPact800"
                    .AddItem "630A"
                    .AddItem "800A"

                Case "NS800_1250"
                    .AddItem "800A"
                    .AddItem "1250A"

                Case "NS800_1600"                  'CORREGIDO: antes compartia lista con GoPact150
                    .AddItem "800A"
                    .AddItem "1250A"
                    .AddItem "1600A"

                Case "NWFIJO", "NWEXTRAIBLE", "MTZFIJO", "MTZEXTRAIBLE", _
                    "MVSFIJO", "MVSEXTRAIBLE"
                    .AddItem "800A"
                    .AddItem "1250A"
                    .AddItem "1600A"
                    .AddItem "3200A"
                    .AddItem "4000A"
            End Select

            If .ListCount = 1 Then .ListIndex = 0
        End With
    End Sub
    '----------------------------------------------------------- ORIENTACION
    '----------------------------------------------------------------------
    ' LLENA LA LISTA DE ORIENTACIONES (como va montado el interruptor).
    ' Opciones posibles: Horizontal, Vertical, V.Compacta (vertical compacta),
    ' V.Extendida (vertical extendida) y H.Compuesta (horizontal compuesta).
    '   REGLA 1: si la medida es 400 mm -> solo Vertical.
    '   REGLA 2: si es 720 mm o mas -> depende del tipo de UF y del frame:
    '            - SIA: segun el frame.
    '            - SFA: siempre Horizontal.
    '            - SFI / SFC: segun la tabla de frames de abajo.
    '----------------------------------------------------------------------
    Private Sub LlenarOrientacion()
        Dim sTipo As String, sFrame As String, sMedida As String

        sTipo = Txt("TipoUF")
        sFrame = Txt("FrameUF")
        sMedida = Txt("MedidaUF")

        With Cbo("OrientacionUF")
            .Clear
            If sFrame = "" Or sMedida = "" Then Exit Sub

            '--- REGLA 1: manda la medida. En 400 mm solo hay montaje vertical.
            If sMedida = "400" Then

                .AddItem "Vertical"

                'Si en 400 mm algun frame debe conservar su nombre propio de vertical
                '(por ejemplo "V.Compacta" en CVS100 / NSX100), reemplace la linea
                'anterior por:
                '
                'Select Case sFrame
                '    Case "CVS100", "NSX100": .AddItem "V.Compacta"
                '    Case Else:               .AddItem "Vertical"
                'End Select

            Else
                '--- REGLA 2: en 720 mm depende del tipo de UF y del frame.
                Select Case sTipo
                    Case "SIA - Integral Abatible"
                        Select Case sFrame
                            Case "EZC100", "EZC250", "CVS100", "CVS250", "NSX250"
                                .AddItem "Horizontal"
                            Case "CVS630", "NSX630", "NS800_1600"
                                .AddItem "Horizontal"
                                .AddItem "V.Extendida"
                            Case "NWFIJO", "NWEXTRAIBLE", "MTZFIJO", "MTZEXTRAIBLE", _
                                "MVSFIJO", "MVSEXTRAIBLE"
                                .AddItem "Vertical"
                        End Select
                    case "SFA - Fijo Atornillado"
                        .AddItem "Horizontal"
                    Case Else       'SFI - Frontal Interno / SFC - Frontal Compacto
                        Select Case sFrame
                            '--- Solo Vertical ------------------------------------------------------
                            Case "MiniBreaker", "MiniBreaker_ONKA", "Guardamotor", "NS800_1250", _
                                "NWFIJO", "NWEXTRAIBLE", _ 
                                "MTZFIJO", "MTZEXTRAIBLE", _
                                "MVSFIJO", "MVSEXTRAIBLE"
                                .AddItem "Vertical"
                            '--- Solo Horizontal ----------------------------------------------------
                            Case "EZC630", "GoPact800"
                                .AddItem "Horizontal"

                            '--- Horizontal + H.Compuesta -------------------------------------------
                            Case "GoPact400"
                                .AddItem "Horizontal"
                                .AddItem "H.Compuesta"

                            '--- Horizontal + V.Extendida -------------------------------------------
                            Case "CVS630", "NSX630", "NS800_1600"
                                .AddItem "Horizontal"
                                .AddItem "V.Extendida"

                            '--- Horizontal + V.Compacta + H.Compuesta ------------------------------
                            Case "EZC100", "GoPact100", "GoPact150"   'GoPact150 = filas "GoPact100" de la tabla
                                .AddItem "Horizontal"
                                .AddItem "V.Compacta"
                                .AddItem "H.Compuesta"

                            '--- Horizontal + V.Extendida + H.Compuesta -----------------------------
                            Case "GoPact200", "GoPact250"
                                .AddItem "Horizontal"
                                .AddItem "V.Extendida"
                                .AddItem "H.Compuesta"

                            '--- Horizontal + V.Compacta + V.Extendida + H.Compuesta ----------------
                            Case "EZC250", "CVS250", "NSX250"
                                .AddItem "Horizontal"
                                .AddItem "V.Compacta"
                                .AddItem "V.Extendida"
                                .AddItem "H.Compuesta"

                            '--- Frames sin definición en la tabla ----------------------------------
                            Case "CVS100", "NSX100"
                                .AddItem "V.Compacta"
                            Case Else
                                'Frame no reconocido: no se agregan opciones
                        End Select
                End Select
            End If

            If .ListCount = 1 Then .ListIndex = 0
        End With
    End Sub 
    '-------------------------------------------------------------- MANDO
    ' SFI / SFC -> Toggle      SIA -> Prolongado
    ' (era tu "OPeracion_Mando"; va Private, no Public, y sin evento propio
    '  porque nada depende de MandoUF)

    '----------------------------------------------------------------------
    ' LLENA LA LISTA DE MANDO (como se acciona el interruptor).
    '   - Interruptores grandes (NW, MTZ, MVS)  -> Motorizado
    '   - SFI / SFC                             -> Toggle (palanca)
    '   - SIA / SFA                             -> Prolongado (manija extendida)
    '----------------------------------------------------------------------
    Private Sub LlenarMando()
        Dim sTipo As String, sFrame As String
        sTipo = Txt("TipoUF")
        sFrame = Txt("FrameUF")          'ESTO es lo que faltaba

        With Cbo("MandoUF")
            .Clear
            If sTipo = "" Or sFrame = "" Then Exit Sub

            If EsMotorizado(sFrame) Then
                .AddItem "Motorizado"
            Else
                Select Case sTipo
                    Case "SFI - Frontal Interno", "SFC - Frontal Compacto"
                        .AddItem "Toggle"
                    Case "SIA - Integral Abatible", "SFA - Fijo Atornillado"
                        .AddItem "Prolongado"
                End Select
            End If

            If .ListCount = 1 Then .ListIndex = 0
        End With
    End Sub

    '----------------------------------------------------------------------
    ' Responde Verdadero si el frame es de los grandes que van motorizados
    ' (NW, MTZ y MVS, en version fija o extraible).
    '----------------------------------------------------------------------
    Private Function EsMotorizado(ByVal sFrame As String) As Boolean
        Select Case sFrame
            Case "NWFIJO", "NWEXTRAIBLE", "MTZFIJO", "MTZEXTRAIBLE", _
                "MVSFIJO", "MVSEXTRAIBLE"
                EsMotorizado = True
            Case Else
                EsMotorizado = False
        End Select
    End Function
    '------------------------------------------------------- FUNCIONALIDAD
    ' 400 mm -> solo Carga        720 mm -> Carga y Totalizador
    ' H.Compuesta -> solo Totalizador
    ' Horizontal  -> Carga y Totalizador
    ' Verticales  -> segun la medida (400 mm no admite Totalizador)
    '----------------------------------------------------------------------
    ' LLENA LA LISTA DE FUNCIONALIDAD: Carga o Totalizador.
    '   Carga       = el interruptor alimenta un circuito/salida.
    '   Totalizador = el interruptor principal que protege todo el tablero.
    ' Reglas:
    '   - H.Compuesta              -> solo Totalizador
    '   - Horizontal en SFA        -> solo Carga
    '   - Horizontal en SIA        -> solo Totalizador
    '   - Horizontal en SFI / SFC  -> Carga y Totalizador
    '   - Verticales en 400 mm     -> solo Carga
    '   - Verticales en 720 mm     -> Carga y Totalizador
    '----------------------------------------------------------------------
    Private Sub LlenarFuncionalidad()
        Dim sMedida As String, sOrient As String
        sMedida = Txt("MedidaUF")
        sOrient = Txt("OrientacionUF")

        With Cbo("FuncionalidadUF")
            .Clear
            If sMedida = "" Then Exit Sub

            Select Case sOrient

                Case "H.Compuesta"
                    .AddItem "Totalizador"

                Case "Horizontal"
                    if Me.OleObjects("TipoUF").Object.Value = "SFA - Fijo Atornillado" Then
                        .AddItem "Carga"
                    elseif Me.OleObjects("TipoUF").Object.Value = "SIA - Integral Abatible" Then
                        .AddItem "Totalizador"
                    else 
                        .AddItem "Carga"
                        .AddItem "Totalizador"
                    end if    
                Case Else   'Vertical, V.Extendida, V.Compacta o aun sin elegir
                    Select Case sMedida
                        Case "400"
                            .AddItem "Carga"
                        Case "720"
                            .AddItem "Carga"
                            .AddItem "Totalizador"
                    End Select

            End Select

            If .ListCount = 1 Then .ListIndex = 0
        End With
    End Sub
    '------------------------------------------------------------ CONEXION
    ' Manda la orientacion:
    '   Vertical / V.Extendida / V.Compacta -> Superior  (igual en 400 y 720
    ' Verticales   -> Superior
    ' H.Compuesta  -> solo Derecha
    ' Horizontal   -> Carga: Derecha e Izquierda / Totalizador: solo Derecha
    '----------------------------------------------------------------------
    ' LLENA LA LISTA DE CONEXION (por donde entran los cables/barras).
    '   - Vertical, V.Extendida, V.Compacta -> Superior
    '   - H.Compuesta                       -> Derecha
    '   - Horizontal + Carga                -> Derecha e Izquierda
    '                                          (en SFA solo Derecha)
    '   - Horizontal + Totalizador          -> Izquierda
    ' OJO: el comentario original de arriba dice 'Totalizador: solo Derecha',
    ' pero el codigo agrega 'Izquierda'. Vale la pena confirmar cual es correcto.
    '----------------------------------------------------------------------
    Private Sub LlenarConexion()
        Dim sOrient As String, sFunc As String

        sOrient = Txt("OrientacionUF")
        sFunc = Txt("FuncionalidadUF")

        With Cbo("ConexionUF")
            .Clear
            If sOrient = "" Or sFunc = "" Then Exit Sub

            Select Case sOrient

                Case "Vertical", "V.Extendida", "V.Compacta"
                    .AddItem "Superior"

                Case "H.Compuesta"
                    .AddItem "Derecha"

                Case "Horizontal"
                    Select Case sFunc
                        Case "Carga"
                            if Me.OleObjects("TipoUF").Object.Value = "SFA - Fijo Atornillado" Then
                                .AddItem "Derecha"
                            else 
                                .AddItem "Derecha"    
                                .AddItem "Izquierda"
                            end if
                        Case "Totalizador"
                            .AddItem "Izquierda"
                    End Select

            End Select

            If .ListCount = 1 Then .ListIndex = 0
        End With
    End Sub
'UNIDADES FUNCIONALES LISAS
    '----------------------------------------------------------------------
    ' EVENTO: el usuario cambia el tipo de UNIDAD LISA (modulo sin equipo,
    ' solo tapa). Llena la lista de alturas disponibles (en unidades "u"):
    '   SFI / SFC -> 1u a 12u     SIA -> 5u a 12u
    '   SFA       -> 2u a 12u     SIC -> 5u a 11u
    '----------------------------------------------------------------------
    Private sub TipoLSS_Change()
        dim dato As String
        dato = Me.OleObjects("TipoLSS").Object.Value
        with Me.OleObjects("UnidadesLSS").Object
            .Clear
            Select case dato
                case "SFI - Frontal Interno","SFC - Frontal Compacto"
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
                case "SIA - Integral Abatible" 
                    .AddItem "5u"  
                    .AddItem "6u"
                    .AddItem "7u"
                    .AddItem "8u"
                    .AddItem "9u"
                    .AddItem "10u"
                    .AddItem "11u"
                    .AddItem "12u"
                case "SFA - Fijo Atornillado"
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
                case "SIC - Placa de Control"
                    .AddItem "5u"     
                    .AddItem "6u"
                    .AddItem "7u"
                    .AddItem "8u"
                    .AddItem "9u"
                    .AddItem "10u"
                    .AddItem "11u"
            end select
        end with
    end sub 
'CONTACTORES
    '----------------------------------------------------------------------
    ' EVENTO: el usuario elige el equipo de CONTACTORES.
    ' Llena dos listas:
    '   VistaCT  -> con o sin frente muerto (tapa que cubre partes con tension)
    '   TamanoCT -> talla del contactor (Talla 1-2, Talla 3) o 4u para A-Unit
    '----------------------------------------------------------------------
    Private sub EquipoCT_Change()
        dim dato as string
        dato = Me.OleObjects("EquipoCT").Object.Value
        with Me.oleobjects("VistaCT").Object
            .clear
            select case dato
                case "A-Unit (Barra + Mini)"
                    .AddItem "Sin frente muerto"
                case "Contactores"
                    .AddItem "Con frente muerto"
                    .AddItem "Sin frente muerto"
            end select
        end with
        With Me.OleObjects("TamañoCT").Object
            .Clear
            Select Case dato
                Case "A-Unit (Barra + Mini)"
                    .AddItem "4u"
                Case "Contactores"
                    .AddItem "Talla 1-2"
                    .AddItem "Talla 3"
            End Select
        End With
    end sub
'DPS
    '----------------------------------------------------------------------
    ' EVENTO: el usuario elige el FABRICANTE del DPS
    ' (DPS = Dispositivo de Proteccion contra Sobretensiones).
    ' Llena dos listas:
    '   EquipoDPS -> interruptor que acompana al DPS. Depende del fabricante
    '                y, si no es HWA ni Ciprotec, tambien del tipo de unidad.
    '   AnchoDPS  -> HWA solo en 720 mm; los demas en 400 o 720 mm.
    '----------------------------------------------------------------------
    Private sub FabriUNDPS_Change() 
        Dim dato As String, dato2 As String
        dato = Me.OleObjects("FabriUNDPS").Object.Value
        dato2 = Me.OleObjects("TipoUNDPS").Object.Value
        With Me.OleObjects("EquipoDPS").Object   
        .Clear
        select case dato
            
            case "HWA"
           
                .AddItem "NSX100"
                .AddItem "EZC100"
                .AddItem "CVS100"
            case "Ciprotec" 
                .AddItem "MiniBreaker"
                .AddItem "NSX100"
                .AddItem "EZC100"
                .AddItem "CVS100"   
            case else   
                if dato2 = "SFI - Frontal Interno" then 
                    .AddItem "MiniBreaker"
                    .AddItem "NSX100"
                    .AddItem "EZC100"
                    .AddItem "CVS100"
                elseif dato2 = "SIA - Integral Abatible" then
                    .AddItem "NSX100"
                    .AddItem "EZC100"
                    .AddItem "CVS100"
                end if
            end select
        End With
        With Me.OleObjects("AnchoDPS").Object
            .Clear
            Select Case dato
                Case "HWA"
                    .AddItem "720"
                case else
                    .AddItem "400"   
                    .AddItem "720"
            End Select
        End With 
    End Sub  
    '----------------------------------------------------------------------
    ' EVENTO: el usuario elige el tipo de unidad del DPS.
    ' Llena el Mando: SFI/SFC -> Toggle,  SIA -> Prolongado.
    '----------------------------------------------------------------------
    Private sub TipoUNDPS_Change()  
        Dim dato As String
        dato = Me.OleObjects("TipoUNDPS").Object.Value
        With Me.OleObjects("MandoDPS").Object
            .Clear
            select case dato
                case "SFI - Frontal Interno","SFC - Frontal Compacto"
                    .AddItem "Toggle"
                case "SIA - Integral Abatible"
                    .AddItem "Prolongado"
            end select
        End With
    End Sub
'Accesorios de control  
    '----------------------------------------------------------------------
    ' EVENTO: el usuario elige un ACCESORIO DE CONTROL (clavija, piloto,
    ' selector, pulsador...). Llena la lista de vistas del dibujo:
    '   - Clavijas -> Frontal, Derecha/Izquierda, Abierta/Cerrada
    '   - El resto -> NA (no aplica, solo hay una vista)
    '----------------------------------------------------------------------
    Private sub ElementoCTR_Change()
        Dim dato As String
        dato = Me.OleObjects("ElementoCTR").Object.Value
        With Me.OleObjects("vistaACCCTR").Object
            .Clear
            select case dato
                case "ClavijaRoja", "ClavijaAzul"
                    .AddItem "Frontal"
                    .AddItem "Derecha_Abierta"
                    .AddItem "Derecha_Cerrada"
                    .AddItem "Izquierda_Abierta"
                    .AddItem "Izquierda_Cerrada"
                case else
                    .AddItem "NA"
            end select
        End With
    End Sub
'Servicios Auxiliares
    '----------------------------------------------------------------------
    ' Activa o desactiva las listas de Ancho y Unidades de SERVICIOS
    ' AUXILIARES segun el tipo de montaje:
    '   A-Unit   -> se desactivan (no se necesitan).
    '   Cubiculo -> se activan para que el usuario elija.
    ' Nota: aunque termina en _Change no es un evento; la llama MontajeSV_Change.
    '----------------------------------------------------------------------
    Public sub  Habilitar_combos_Change()
        Dim dato As String
        dato = Me.OleObjects("MontajeSV").Object.Value  
        select case dato
            case "A-Unit"
                Me.OleObjects("AnchoSV").Object.Enabled = False
                Me.OleObjects("UnidadesSV").Object.Enabled = False
            case "Cubiculo"
                Me.OleObjects("AnchoSV").Object.Enabled = True
                Me.OleObjects("UnidadesSV").Object.Enabled = True
        end select
    End sub  
    '----------------------------------------------------------------------
    ' EVENTO: el usuario elige el MONTAJE de servicios auxiliares.
    ' 1. Activa/desactiva Ancho y Unidades (Habilitar_combos_Change).
    ' 2. Llena la lista de equipos que se pueden montar:
    '    A-Unit   -> Iluminacion, Cambio de tension, Switch, ATS, etc.
    '    Cubiculo -> BusBar, Transformador.
    '----------------------------------------------------------------------
    Private sub MontajeSV_Change()
        Habilitar_combos_Change
        Dim dato As String
        dato = Me.OleObjects("MontajeSV").Object.Value
        With Me.OleObjects("EquipoSV").Object
            .Clear
            select case dato
                case "A-Unit"
                .AddItem "Iluminación"
                .AddItem "Cambio Tension"
                .AddItem "Batery.ST"
                .AddItem "Pont I/O"
                .AddItem "Switch"
                .AddItem "GateWay"
                .AddItem "Toma Corriente"
                .AddItem "A_UnitBB_400"
                .AddItem "ATSPREMIUM"
                .AddItem "ATSESTANDAR"
                .AddItem "ATSBASIC"

                case "Cubiculo"
                    .AddItem "BusBar"
                    '.AddItem "BusBar_MINI"
                    '.AddItem "Ventilacion"
                    .AddItem "Transformador"
            end select
        end with    
    End sub 
    '----------------------------------------------------------------------
    ' EVENTO: el usuario elige el EQUIPO de servicios auxiliares.
    ' Llena Unidades (alto en "u") y Ancho (mm) segun el equipo.
    '----------------------------------------------------------------------
    Private sub EquipoSV_Change()
        dim dato as string
        dato = Me.OleObjects("EquipoSV").Object.Value
        with Me.oleobjects("UnidadesSV").Object
        .clear
        select case dato
            case "BusBar","BusBar_MINI"
                .AddItem "NA"
            case "Ventilacion"   
                .AddItem "5u" 
                .AddItem "6u"
                .AddItem "7u"
            case "Transformador" 
                .AddItem "8u"   
                .AddItem "12u"
                .AddItem "15u"
            end select
        end with
        with Me.OleObjects("AnchoSV").Object
            .Clear
            Select case dato
                case "BusBar"
                    .AddItem "400"
                case "BusBar_MINI"
                    .AddItem "720"
                case else 
                    .AddItem "400"   
                    .AddItem "720"
            end select 
        end with 
    end sub   
'Placas de Control
    '----------------------------------------------------------------------
    ' EVENTO: el usuario elige la VISTA de la PLACA DE CONTROL
    ' (Frontal o Lateral). Llena la lista de equipos segun tamano + vista:
    '   Lateral          -> siempre Liso
    '   Frontal Pequena  -> PM (medidor)
    '   Frontal Grande   -> ATS Premium / Estandar / Basica
    '   Frontal Mediana  -> ATL600, DCRL5, Rapidus
    ' Nota: depende tambien de TamanoPC, pero solo se recalcula al cambiar
    ' la vista. Si el usuario cambia el tamano, debe volver a elegir la vista.
    '----------------------------------------------------------------------
    Private sub VistaPC_Change()
        Dim dato1 As String, dato2 As String
        dato1 = Me.OleObjects("VistaPC").Object.Value
        dato2 = Me.OleObjects("TamanoPC").Object.Value
        With Me.OleObjects("EquipoPC").Object
            .Clear
            select case dato2
                case "Pequeña" 
                    if dato1 = "Lateral" then
                        .AddItem "Liso" 
                    elseif dato1 = "Frontal" then
                        '.AddItem "Liso"
                        .AddItem "PM"
                        '.AddItem "ATS PREMIUM"
                        '.AddItem "ATS ESTANDAR"
                        '.AddItem "ATS BASICA"
                    end if 
                case "Grande"  
                    if dato1 = "Lateral" then
                        .AddItem "Liso" 
                    elseif dato1 = "Frontal" then  
                        '.AddItem "Liso"
                        .AddItem "ATS PREMIUM"
                        .AddItem "ATS ESTANDAR"
                        .AddItem "ATS BASICA"
                    end if
                Case "Mediana"
                    if dato1 = "Lateral" then   
                        .AddItem "Liso" 
                    elseif dato1 = "Frontal" then  
                        '.AddItem "Liso" 
                        .AddItem "ATL600"
                        .AddItem "DCRL5"
                        .AddItem "Rapidus"
                    end if 
            end select
        end with
    End sub 
    '----------------------------------------------------------------------
    ' EVENTO: el usuario elige el EQUIPO de la placa de control.
    ' Llena la lista de Disponibilidad:
    '   Liso / PM          -> NA
    '   ATS                -> Externa
    '   DCRL5              -> 5 Pasos
    '   ATL600 / Rapidus   -> 6 a 14 Pasos (pasos del banco de condensadores)
    '----------------------------------------------------------------------
    private sub  EquipoPC_Change() 
        Dim dato As String, dato2 As String
        dato = Me.OleObjects("EquipoPC").Object.Value 
        with Me.oleobjects("DisponibilidadPC").Object
            .clear
            select case dato
                case "Liso","PM"
                    .AddItem "NA"
                case "ATS PREMIUM","ATS ESTANDAR","ATS BASICA"
                    'IF dato2 = "Pequeña" then
                       ' .AddItem "Interna"
                   ' elseif dato2 = "Grande" then
                        .AddItem "Externa"
                   ' end if
                case "DCRL5"
                    .AddItem "5 Pasos" 
                case "ATL600","Rapidus"
                    .AddItem "6 Pasos"
                    .AddItem "7 Pasos"
                    .AddItem "8 Pasos"
                    .AddItem "9 Pasos"
                    .AddItem "10 Pasos"
                    .AddItem "11 Pasos"
                    .AddItem "12 Pasos"
                    .AddItem "13 Pasos"
                    .AddItem "14 Pasos"
            end select
        end with
    end sub    
'Compensacion
    '----------------------------------------------------------------------
    ' EVENTO: el usuario elige la PRESENTACION de COMPENSACION
    ' (compensacion = bancos de condensadores para mejorar el factor de
    ' potencia). Llena la lista de equipos:
    '   Cubiculo -> interruptor + contactor, o botellas (condensadores)
    '   Columna  -> interruptores grandes (EZC630, CVS630, NSX630)
    '----------------------------------------------------------------------
    Private sub PresentacionCOM_Change()
        dim dato as string
        dato = Me.OleObjects("PresentacionCOM").Object.Value
        with Me.OleObjects("EquipoCOM").Object
            .Clear
            select case dato
                case "Cubiculo"
                    .AddItem "EZC100_Contactor"
                    .AddItem "CVS250_Contactor"
                    .AddItem "NSX250_Contactor"
                    .AddItem "GoPact250_Contactor"
                    .AddItem "GoPack100_Contactor"
                    .additem "Botellas_Grandes"
                    .additem "Botellas_Medianas"
                    .additem "Botellas_Pequenas"
                case "Columna" 
                    .AddItem "EZC630"
                    .AddItem "CVS630"
                    .AddItem "NSX630"
                end select
        end with
    end sub
    '----------------------------------------------------------------------
    ' EVENTO: el usuario elige el EQUIPO de compensacion.
    ' Llena la lista de Medidas (mm):
    '   Botellas      -> 720 o 400
    '   Contactores   -> 720
    '   Columnas 630  -> 1800 o 2000 (altura de la columna)
    '----------------------------------------------------------------------
    Private sub EquipoCOM_Change()
        Dim dato As String
        dato = Me.OleObjects("EquipoCOM").Object.Value
        With Me.OleObjects("MedidaCOM").Object 
            .Clear
            select case dato   
                case "Botellas_Grandes","Botellas_Medianas","Botellas_Pequenas"
                    .AddItem "720" 
                    .AddItem "400"
                case "GoPact250_Contactor","GoPack100_Contactor","NSX250_Contactor","CVS250_Contactor","EZC100_Contactor"
                    .AddItem "720" 
                case "EZC630" ,"CVS630","NSX630"
                    .AddItem "1800"  
                    .AddItem "2000" 
            end select
        end with
    end sub
    '----------------------------------------------------------------------
    ' EVENTO: el usuario elige la MEDIDA de compensacion.
    ' Llena la lista de Unidades (alto en "u") segun medida + equipo.
    '   Botellas grandes -> 12   medianas/contactores -> 10   pequenas -> 8
    '   Columnas (1800/2000) -> 400
    '----------------------------------------------------------------------
    private sub MedidaCOM_Change()   
        Dim dato As String, dato2 As String
        dato = Me.OleObjects("MedidaCOM").Object.Value
        dato2 = Me.OleObjects("EquipoCOM").Object.Value 
        with Me.OleObjects("UnidadCOM").Object
            .Clear
            select case dato
                case "720"
                    Select case dato2 
                        case"Botellas_Grandes" 
                            .AddItem "12"
                        case "Botellas_Medianas","CVS250_Contactor","EZC100_Contactor" ,"GoPact250_Contactor","GoPack100_Contactor","NSX250_Contactor"
                            .AddItem "10"   
                        case "Botellas_Pequenas" 
                            .AddItem "8"
                    end select 
                case "400"     
                    Select case dato2 
                        case"Botellas_Grandes" 
                            .AddItem "12"
                        case "Botellas_Medianas"
                            .AddItem "10"   
                        case "Botellas_Pequenas" 
                            .AddItem "8"
                    end select  
                Case "1800","2000"
                    .AddItem "400"  
            end select
        end with
    end sub  
'BARRAJE
    '----------------------------------------------------------------------
    ' EVENTO: el usuario elige la ORIENTACION del BARRAJE
    ' (barraje = barras de cobre que reparten la energia en el tablero).
    ' Llena la lista de Amperajes:
    '   Horizontal Bus Bar       -> de 400A a 4000A
    '   Horizontal Tierra Neutro -> NA
    '   Vertical Bus Bar         -> 1250A (y 1600A en la linea Opcion2)
    '----------------------------------------------------------------------
    Private sub OrientacionBRR_Change()
        Dim dato As String
        dato = Me.OleObjects("OrientacionBRR").Object.Value
        With Me.OleObjects("AmperajeBRR").Object
            .Clear
            select case dato
                case "Horizontal Bus Bar"
                    .AddItem "400A"
                    .AddItem "400_630A"
                    .AddItem "630_1250A"
                    .AddItem "800_1250A"
                    .AddItem "1600_2500A"
                    .AddItem "3200A"
                    .AddItem "4000A"
                case "Horizontal Tierra Neutro"   
                    .AddItem "NA" 
                case "Vertical Bus Bar"
                    IF MenuUnidades = "Opcion1" or MenuUnidades = "Opcion0" Then
                    .AddItem "1250A"  
                    elseif MenuUnidades = "Opcion2" Then
                    .AddItem "1250A"
                    .AddItem "1600A"
                    end if
            end select
        end with
    end sub 
    '----------------------------------------------------------------------
    ' EVENTO: el usuario elige el AMPERAJE del barraje.
    ' Llena la lista de Medidas segun orientacion + amperaje.
    ' En barraje vertical la medida es la ALTURA del tablero y depende
    ' tambien de la linea de producto (MenuUnidades).
    '----------------------------------------------------------------------
    Private sub AmperajeBRR_Change()
        Dim dato As String,dato2 As String
        dato = Me.OleObjects("OrientacionBRR").Object.Value
        dato2 = Me.OleObjects("AmperajeBRR").Object.Value

        With Me.OleObjects("MedidaBRR").Object
            .Clear
            select case dato
                case "Horizontal Bus Bar"
                    Select Case dato2
                        Case "400A", "800_1250A"
                            .AddItem "400"
                        Case "630_1250A"
                            .AddItem "400"
                            .AddItem "720"
                        case "1600_2500A" 
                            .AddItem "400"
                            .AddItem "720"  
                            .AddItem "1120" 
                        Case "3200A","4000A"
                            .AddItem "720"
                            .AddItem "1120"
                        case  "400_630A"  
                            .AddItem "720" 
                    End Select
                case "Horizontal Tierra Neutro"   
                    .AddItem "720"
                Case "Vertical Bus Bar"
                    select case dato2
                        case "1250A"
                            if MenuUnidades = "Opcion0" Then
                            .AddItem "1600"
                            elseif MenuUnidades = "Opcion1" Then
                            .AddItem "1800"
                            .AddItem "2000"
                            elseif MenuUnidades = "Opcion2" Then
                            .AddItem "1800"
                            .AddItem "2000"
                            .AddItem "2200"
                            end if
                        case "1600A"
                            .AddItem "1800"
                            .AddItem "2000"
                            .AddItem "2200"
                    end select
            end select
        end with
    end sub
'TRANFERENCIAS
    '----------------------------------------------------------------------
    ' EVENTO: el usuario elige la ORIENTACION de la TRANSFERENCIA
    ' (transferencia = equipo que cambia la alimentacion entre red y planta).
    ' Llena la lista de equipos:
    '   Vertical   -> interruptores individuales
    '   Horizontal -> pares de interruptores (terminan en X2)
    '----------------------------------------------------------------------
    Private sub OrientacionTRF_Change()
        DIM dato As String
        dato = Me.OleObjects("OrientacionTRF").Object.Value
        With Me.OleObjects("EquipoTRF").Object
            .Clear
            select case dato 
                case "Vertical"
                    .additem "EZC250"
                    .additem "EZC630"
                    .additem "CVS250"
                    .additem "CVS630"
                    .additem "NSX250"
                    .additem "NSX630"
                    .additem "GoPact250"
                    .additem "GoPact400"
                    .additem "NS800"
                case "Horizontal"   
                    .additem "EZC250X2"
                    .additem "CVS250X2" 
                    .additem "NSX250X2"
                    .additem "GoPact250X2"
            end select
        end with
    end sub
    '----------------------------------------------------------------------
    ' EVENTO: el usuario elige el EQUIPO de transferencia.
    ' Llena la lista de Mando: Manual, Motorizado o ambos segun el equipo.
    ' Ojo: el combo de mando se llama "MandoTFF" (con doble F).
    '----------------------------------------------------------------------
    Private sub EquipoTRF_Change()
        Dim dato As String
        dato = Me.OleObjects("EquipoTRF").Object.Value
        With Me.OleObjects("MandoTFF").Object
            .Clear
            select case dato 
                case "CVS250","CVS630","NSX250","NSX630"
                    .AddItem "Manual"
                    .AddItem "Motorizado"
                CASE "EZC250","EZC630","GoPact250","GoPact400"
                    .AddItem "Manual"
                case "NS800"
                    .AddItem "Motorizado"
                Case "EZC250X2","CVS250X2","NSX250X2","GoPact250X2"
                    .AddItem "Manual"    
            end select
        end with
    end sub
   '----------------------------------------------------------------------
   ' EVENTO: el usuario elige el MANDO de la transferencia.
   ' Llena la Conexion segun la orientacion:
   '   Vertical -> Superior      Horizontal -> NA
   '----------------------------------------------------------------------
   Private sub MandoTFF_Change()
        Dim dato As String
        dato = Me.OleObjects("OrientacionTRF").Object.Value
        With Me.OleObjects("ConexionTRF").Object
            .Clear
                SELECT CASE dato
                    CASE "Vertical"
                        .AddItem "Superior"
                    CASE "Horizontal"   
                        .AddItem "NA"
            end select
        end with
    end sub
    
'Accesorio MTM
    '----------------------------------------------------------------------
    ' EVENTO: el usuario elige un ACCESORIO MTM (techo, cancamo, hablador,
    ' angulo, cubierta, ventilador, celosias, chapa...).
    ' Llena la lista de medidas:
    '   Techo / Hablador frontal -> 200, 400, 720
    '   Techo lateral            -> 400, 600
    '   Los demas                -> NA (tamano unico)
    '----------------------------------------------------------------------
    Private sub TipoACC_Change()
        Dim dato As String
        dato = Me.OleObjects("TipoACC").Object.Value
        with Me.OleObjects("MedidaACC").Object
            .Clear
            select case dato
                case "Techo_Frontal","Hablador_Frontal"
                    .AddItem "200"
                    .AddItem "400"
                    .AddItem "720"
                case "Techo Lateral"    
                    .AddItem "400"
                    .AddItem "600"
                case "Cancamo_Frontal", "Cancamo_Lateral","Celosidas_Grande","Celosidas_Pequeña", _
                        "Chapa_Antivandalica","Hablador_Lateral","Angulo_Frontal","Angulo Lateral", _
                        "Cubierta Frontal","Ventilador_Frontal","Cubierta_Frontal"
                    .AddItem "NA" 
                case else
                    .AddItem "No se reconoce"  
                end select
        end with
    end sub      
'ETIQUETAS
    '----------------------------------------------------------------------
    ' EVENTO: el usuario elige la CLASE de ETIQUETA:
    '   Etiqueta          -> avisos de seguridad, voltajes, mantenimiento...
    '   Linea de Producto -> logos de las lineas (B_Rack, G_Flex, T_Power...)
    '   Logo de clientes  -> logos de clientes
    ' 1. Cambia el titulo del tercer dato (Clase_etiqueta).
    ' 2. Llena la lista de tipos de etiqueta de esa clase.
    '----------------------------------------------------------------------
    Private Sub ClaseETQ_Change()  
        Clase_etiqueta
        Dim dato As String
        dato = Me.OleObjects("ClaseETQ").Object.Value
        with Me.OleObjects("TipoETQ").Object  
            .Clear
            select case dato
                case "Etiqueta" 
                    .AddItem "Codigo_QR"   
                    .AddItem "Placa_GR"   
                    .AddItem "Riesgo_electrico1" 
                    .AddItem "Ventilación"
                    .AddItem "Descarga"
                    .AddItem "Riesgo_electrico2"
                    .AddItem "Advertencia_choque_electrico"
                    .AddItem "Riesgo_electricoV1"
                    .AddItem "Riesgo_electricoV2"
                    .AddItem "Riesgo_electricoV3"
                    .AddItem "Choque_electrico_1"
                    .AddItem "Choque_electrico_2"
                    .AddItem "Prohibido_paso"
                    .AddItem "Prohibido_acceso"
                    .AddItem "Respaldo"
                    .AddItem "Peligro_advertencia"
                    .AddItem "Voltaje_peligroso"
                    .AddItem "Voltaje_208"
                    .AddItem "Voltaje_220"
                    .AddItem "Voltaje_440"
                    .AddItem "Voltaje_460"
                    .AddItem "Voltaje_480"
                    .AddItem "Aviso_acometidas"
                    .AddItem "Programador_horario_MedidaACC" 
                    .AddItem "Equipo_medida"
                    .AddItem "Ajuste_higrostato"
                    .AddItem "Inspeccion_DPS"
                    .AddItem "No_manipular_Guaya"
                    .AddItem "Ajuste_corriente"
                    .AddItem "Ajuste_tension"
                    .AddItem "Mantenimiento_filtros"
                    .additem "Senales_extrernas_transferencia"
                    .additem "Parametrizacion_medidor"
                    .additem "Control_produccion"
                    .additem "Incumplimiento_instrucciones"
                    .additem "Mantenimiento"
                    .additem "Cableado"
                    .additem "Superficie_caliente"
                    .additem "Linea"
                    .additem "Generador"
                    .additem "Red"
                    .additem "Transformador"
                    .additem "UPS"
                    .additem "Blindobarra"
                    .additem "Blindobarra_Transformador"
                    .additem "Blindobarra_Generador"
                case "Linea de Producto"
                    .AddItem "B_Rack"
                    .AddItem "C_Rack"
                    .AddItem "C_Box"
                    .AddItem "D_Critical"
                    .additem "E_Center"
                    .additem "G_Flex"
                    .additem "I_MCC"
                    .additem "L_Meter"
                    .additem "M_Board"
                    .additem "P_Ats"
                    .additem "Q_Bank"
                    .additem "S_Energy"
                    .additem "T_Meter"
                    .additem "T_Power"
                    .additem "V_Drive"
                    .additem "X_Proof"
                case "Logo de clientes"    
                    .AddItem "Schneider_Electric"
                    .AddItem "Ecopetrol"
                    .AddItem "SierraCol"
                    .AddItem "Geopark"
                    .AddItem "Tryenergy"
                    .AddItem "Copower"
                    .AddItem "Terpel"
                    .AddItem "La_Fazenda"
                    .AddItem "Canaveral"
                    .AddItem "Parque_Arauco"
                    .AddItem "Parque_Caracoli"
                    .AddItem "Babaria"
                    .AddItem "Higuera_Escalante"
                    .AddItem "ESSA"
                    .AddItem "Postobon"
                    .AddItem "Lycon"
                    .AddItem "Alfrio"
                    .AddItem "ANI"
                    .AddItem "Cool"
                    .AddItem "Delta"
                    .AddItem "Devimar"
                    .AddItem "Energymed"
                    .AddItem "Gecolsa"
                    .AddItem "JE_Jaimes"
                    .AddItem "PQS_Energy"
                    .AddItem "Ruta_Cacao"
                    .AddItem "Telefonica"
                    .AddItem "UTS"
                    .AddItem "UIS"
                    .AddItem "Friocol"
                    .AddItem "2Kinse"
                    .AddItem "EnerteK"
                    .AddItem "Hacer_Ingenieria"
                    .AddItem "MSS_Ingenieria"
                    .AddItem "Kluger"
                    .AddItem "Bimbo"
            end select
        End With
    End Sub  
    '----------------------------------------------------------------------
    ' Cambia el texto del titulo del tercer campo de etiquetas segun la clase:
    '   Etiqueta          -> "Tamano:"  (y se activa la lista)
    '   Linea de Producto -> "Color:"   (y se activa la lista)
    '   Logo de clientes  -> "......"   (y se desactiva, no aplica)
    '----------------------------------------------------------------------
    public sub Clase_etiqueta()
        dim dato as string
        dato = Me.OleObjects("ClaseETQ").Object.Value
        select case dato
            case "Etiqueta"
                ActiveSheet.Shapes("Dato3titulo").TextFrame2.TextRange.Text = "Tamaño:"
                Me.OleObjects("Dato3ETQ").Object.Enabled = true
            case "Linea de Producto"  
                ActiveSheet.Shapes("Dato3titulo").TextFrame2.TextRange.Text = "Color:"
                Me.OleObjects("Dato3ETQ").Object.Enabled = true
            case "Logo de clientes" 
                ActiveSheet.Shapes("Dato3titulo").TextFrame2.TextRange.Text = "......"
                Me.OleObjects("Dato3ETQ").Object.Enabled = false
        end select
    end sub   
    '----------------------------------------------------------------------
    ' EVENTO: el usuario elige el TIPO de etiqueta.
    ' Llena la lista Dato3ETQ:
    '   - Para etiquetas: el tamano (Pequeno, Mediano, Grande).
    '   - Para Linea de Producto: el color (Gris, Azul).
    ' OJO: en un "Select Case" solo se ejecuta el PRIMER caso que coincide.
    ' Por eso Ventilacion, Descarga, Riesgo_electrico2 y Voltaje_peligroso solo
    ' muestran "Pequeno" (estan en el primer caso), aunque abajo aparezcan
    ' otra vez con mas tamanos. Si deben tener mas tamanos, hay que quitarlos
    ' del primer caso.
    '----------------------------------------------------------------------
    Private sub TipoETQ_Change()
        Dim dato As String, dato2 As String
        dato2 = Me.OleObjects("ClaseETQ").Object.Value
        dato = Me.OleObjects("TipoETQ").Object.Value
        with Me.OleObjects("Dato3ETQ").Object
            .clear
            select case dato
                case "Codigo_QR", "Riesgo_electrico1", "Ventilación", "Descarga", "Riesgo_electrico2", _
                     "Voltaje_peligroso", "Voltaje_208", "Voltaje_220", "Voltaje_440", _
                     "Voltaje_460", "Voltaje_480", "Aviso_acometidas", "Programador_horario", "Equipo_medida", _
                     "Ajuste_higrostato", "Inspeccion_DPS", "No_manipular_Guaya", "Ajuste_corriente", "Mantenimiento_filtros", _
                     "Senales_extrernas_transferencia", "Parametrizacion_medidor", "Control_produccion", "Incumplimiento_instrucciones", _
                     "Mantenimiento", "Cableado", "Superficie caliente"
                    .AddItem "Pequeno" 
                case "Ventilación", "Descarga", "Riesgo_electrico2"
                    .AddItem "Pequeno"
                    .AddItem "Mediano"  
                    .AddItem "Grande"
                case "Placa_GR", "Ventilación", "Descarga", "Riesgo_electrico2", "Riesgo_electricoV1", "Riesgo_electricoV2", _
                     "Riesgo_electricoV3", "Choque_electrico_1", "Choque_electrico_2", "Prohibido_paso", "Prohibido_acceso", "Respaldo", _
                     "Generador", "Red", "Transformador", "UPS"  
                    .AddItem "Mediano" 
                case "Advertencia_choque_electrico"
                    .AddItem "Grande" 
                case "Voltaje_peligroso"   
                    .AddItem "Pequeno"
                    .AddItem "Mediano" 
                case "Blindobarra","Blindobarra_Generador","Blindobarra_Transformador"
                    .AddItem "NA"      
            end select 
            Select case dato2
                case "Linea de Producto" 
                    .AddItem "Gris"
                    .AddItem "Azul"
            end select        
        end with

    end sub  
'Conmutadoras
    '----------------------------------------------------------------------
    ' EVENTO: el usuario elige la CORRIENTE de la CONMUTADORA
    ' (conmutadora = selector que cambia entre dos fuentes).
    ' Llena la lista de equipos:
    '   25A -> MiniBreaker   63A -> MiniBreaker o EZC100   125A -> CVS100 o EZC100
    '----------------------------------------------------------------------
    private sub CorrienteCOM_Change()
        Dim dato As String
        dato = Me.OleObjects("CorrienteCOM").Object.Value
        With Me.OleObjects("EquipoCOMT").Object
            .Clear
            Select Case dato      
                Case "25A"   
                    .AddItem "MiniBreaker"
                Case "63A"
                    .AddItem "MiniBreaker"
                    .AddItem "EZC100"
                Case "125A"
                    .AddItem "CVS100"
                    .AddItem "EZC100"
            End Select
        End With
    End Sub     
'Transformadores
    '----------------------------------------------------------------------
    ' EVENTO: el usuario elige la TALLA (potencia) del TRANSFORMADOR.
    ' Llena la lista de anchos:
    '   Hasta 5 kVA -> 400 o 720 mm       10 kVA en adelante -> solo 720 mm
    '----------------------------------------------------------------------
    Private Sub TallaTranf_Change()
        Dim dato As String
        dato = Me.OLEObjects("TallaTranf").Object.Value
        With Me.OLEObjects("AnchoTRF").Object
            .Clear
            select case dato
                Case "0.5_2kVA","3_5kVA"
                    .Additem "400"
                    .Additem "720"
                Case "10_50kVA", "75kVA"   
                    .Additem "720"
            End Select
        End With
    End Sub         
'######################################################################
'#  PARTE 2: AL ENTRAR A LA HOJA
'######################################################################
'----------------------------------------------------------------------
' Worksheet_Activate se ejecuta SOLO cada vez que el usuario abre o
' vuelve a esta hoja. Hace tres cosas:
'   1. Extraer_datos: lee alturas/anchos/IP de las celdas A1-A5 y llena
'      las listas de la envolvente y de unidades lisas.
'   2. Oculta todos los menus emergentes (cuadros con listas), para que
'      la hoja arranque limpia.
'   3. Llena la PRIMERA lista de cada menu. Las demas listas se llenan
'      solas despues, con los eventos _Change de la parte 1.
' Varias listas cambian segun el IP: con IP 30 se ofrece SFC (Frontal
' Compacto); con otros IP se ofrece SFA (Fijo Atornillado).
' Para agregar una opcion nueva a un menu, se agrega una linea .AddItem
' en la seccion de ese menu.
'----------------------------------------------------------------------
Public Sub Worksheet_Activate()
    Extraer_datos
    'ocultar menus emergentes
        ActiveSheet.Shapes("Menu Envolventes").Visible = False
        ActiveSheet.Shapes("Menu UnidadFuncional").Visible = False 
        ActiveSheet.Shapes("Menu Lisas").Visible = False
        ActiveSheet.Shapes("Menu Contactores").Visible = False
        ActiveSheet.Shapes("Menu DPS").Visible = False
        ActiveSheet.Shapes("Menu Equipo CTR").Visible = False
        ActiveSheet.Shapes("Menu ACCESORIOS CTR").Visible = False
        ActiveSheet.Shapes("Menu Equipos").Visible = False
        ActiveSheet.Shapes("Menu Equipos").Visible = False
        ActiveSheet.Shapes("Menu Servicios").Visible = False
        ActiveSheet.Shapes("Menu Placas de control").Visible = False
        ActiveSheet.Shapes("Menu Compensacion").Visible = False
        ActiveSheet.Shapes("Menu Barraje").Visible = False
        'ActiveSheet.Shapes("Menu Transferencias").Visible = False
        ActiveSheet.Shapes("Menu AccesoriosMTM").Visible = False
        ActiveSheet.Shapes("Menu Etiqueta").Visible = False
        activeSheet.Shapes("Menu Acotar").Visible = false
        ActiveSheet.Shapes("Menu Color").Visible = False
        ActiveSheet.Shapes("Menu Transformadores").Visible = False
        ActiveSheet.Shapes("Menu Flange").Visible = False
        
    '============== Envolventes ============================
    '============== Unidades Funcionales ===================
        With  Me.OleObjects("TipoUF").Object
            .Clear
            select case IP
                Case "30"
                if  MenuUnidades = "Opcion2" then
                    .AddItem "SFI - Frontal Interno"
                    .AddItem "SIA - Integral Abatible"
                    .AddItem "SFA - Fijo Atornillado"
                else
                    .AddItem "SFI - Frontal Interno"
                    .AddItem "SFC - Frontal Compacto"
                    .AddItem "SIA - Integral Abatible"
                    .AddItem "SFA - Fijo Atornillado"
                end if
            case else
                .AddItem "SFI - Frontal Interno"
                .AddItem "SIA - Integral Abatible" 
                .AddItem "SFA - Fijo Atornillado"
            end select  
        End With
    '============== Unidades Funcionales Lisas ===================
        With  Me.OleObjects("TipoLSS").Object
            .Clear
            if IP = "30" then
                .AddItem "SFI - Frontal Interno"
                .AddItem "SIA - Integral Abatible"
                .AddItem "SFC - Frontal Compacto"
                .AddItem "SIC - Placa de Control"
            else
                .AddItem "SFI - Frontal Interno"
                .AddItem "SIA - Integral Abatible"
                .AddItem "SFA - Fijo Atornillado"
                .AddItem "SIC - Placa de Control"
            end if
        End With
        'With  Me.OleObjects("AnchoLSS").Object
          ' .Clear
           '.AddItem "400"
           ' .AddItem "720"
        
        'End With
    '============== Contactores ===================
        with Me.OleObjects("EquipoCT").Object
            .Clear
            '.AddItem "A-Unit (Barra + Mini)"
            .AddItem "Contactores"
        End With
    '============== DPS ===================
        With Me.OleObjects("TipoUNDPS").Object
            .Clear
            if IP = "30" then
                .AddItem "SFI - Frontal Interno"
                .AddItem "SIA - Integral Abatible"
                .AddItem "SFC - Frontal Compacto"
            else
                .AddItem "SFI - Frontal Interno"
                .AddItem "SIA - Integral Abatible"
            end if
        End With
        With Me.OleObjects("FabriUNDPS").Object
            .Clear
            .AddItem "Citel"
            .AddItem "HWA"
            .AddItem "Ciprotec"
            .AddItem "Schneider Electric"
            .AddItem "Phoenix Contac"
        End With
    '============== Unidades Funcionales de Control ===================
        Me.OleObjects("TipoCTR").Object.Value = "SFI - Frontal Interno"
        With Me.OleObjects("EquipoCTR").Object
            .Clear
            .AddItem "PM"
            .AddItem "HMI"
            .AddItem "InteliATS_STD"
            .AddItem "ATL600"
            .AddItem "AGC150"
            .AddItem "AGC4"
            .AddItem "DCRL5"
            .AddItem "EASYGEN"
            .AddItem "DSE8610"
            .AddItem "Rapidus"
            .AddItem "Sincronoscopio"
        End With
        with Me.OleObjects("MedidasCTR").Object
            .Clear    
            .AddItem "400"
            .AddItem "720"
        End With
    '============== ACCESORIOS DE CONTROL ===================
        With Me.OleObjects("ElementoCTR").Object
            .Clear
            .AddItem "ClavijaRoja"
            .AddItem "ClavijaAzul"
            .AddItem "Pilotos"
            .AddItem "Parada_Emergencia"
            .AddItem "Selector1"
            .AddItem "Selector2"
            .AddItem "Pulsador"
            .AddItem "Piloto_Verde"
            .AddItem "Piloto_Azul"
            .AddItem "Piloto_Rojo"
            .AddItem "Piloto_Amarillo"
            .AddItem "Piloto_gris"
            .AddItem "Piloto_grisX3"
        End With
    '============== MENU ETOS =================
        With Me.OleObjects("TipoU_ETO").Object   
            .Clear
            .AddItem "SFI - Frontal Interno"
            .AddItem "SFC - Frontal Compacto"
        End With
        With Me.OleObjects("Ancho_ETO").Object
            .Clear
            .AddItem "400"
            .AddItem "720"
        End With
        with Me.OleObjects("Unidades_ETO").Object
            .Clear
            .AddItem "4u"
            .AddItem "5u"
            .AddItem "6u"
            .AddItem "7u"
            .AddItem "8u"
            .AddItem "9u"
            .AddItem "10u"
            .AddItem "11u"
            .AddItem "12u"
        End With
    '============== EQUIPOS INDIVIDUALES ===================
        With Me.OleObjects("EquipoIND").Object
            .Clear
            .AddItem "Contactor"
            .AddItem "Medio_Contactor"
            .AddItem "Amperimetro"
            .AddItem "Voltimetro"
            .AddItem "TH110"
            .AddItem "Transformador"
        End With
    '============== SERVICIOS AUXILIARES ===================
        With Me.OleObjects("MontajeSV").Object
            .Clear
            .AddItem "A-Unit"
            '.AddItem "Cubiculo"
        End With
    '============== PLACAS DE CONTROL ===================  
        With Me.OleObjects("TamanoPC").Object
            .Clear
            .AddItem "Pequeña"
            '.AddItem "Mediana"
            .AddItem "Grande"
        End With
        With Me.OleObjects("VistaPC").Object  
            .Clear
            .AddItem "Frontal"
            .AddItem "Lateral"
        End With
    '============== COMPENSACION ==========================    
        Me.OleObjects("TipoCOM").Object.Value = "SFI - Frontal Interno"
        With Me.OleObjects("PresentacionCOM").Object
            .Clear
            .AddItem "Cubiculo"
            .AddItem "Columna"
        End With
    '============== BARRAJE =============================
        with Me.OleObjects("OrientacionBRR").Object
            .Clear
            .AddItem "Horizontal Bus Bar"
            .AddItem "Horizontal Tierra Neutro"
            .AddItem "Vertical Bus Bar"
        End With
    '============== TRANSFERENCIA =============================
        with Me.OleObjects("TipoUnidadTRF").Object
            .Clear
            .AddItem "SFI - Frontal Interno"
        End With
        with Me.OleObjects("OrientacionTRF").Object
            .Clear
            .AddItem "Horizontal"
            .AddItem "Vertical"
        End With
        With Me.OleObjects("AnchoTFR").Object
            .Clear
            .AddItem "720"
        End With
    '============== Accesorios MTM  =============================
        with Me.OleObjects("TipoACC").Object
            .Clear
            .AddItem "Techo_Frontal"
            '.AddItem "Techo_Laterial"
            .AddItem "Cancamo_Frontal"
            '.AddItem "Cancamo_Lateral"
            .AddItem "Hablador_Frontal"
            '.AddItem "Hablador_Lateral"
            .AddItem "Angulo_Frontal"
            '.AddItem "Angulo_Lateral"
            .AddItem "Cubierta_Frontal"
            '.AddItem "Cubierta_Lateral"
            .AddItem "Ventilador_Frontal"
            '.AddItem "Ventilador_Superior"
            '.AddItem "Ventilador_Lateral"
            .AddItem "Celosidas_Pequeña"
            .AddItem "Celosidas_Grande"
            .AddItem "Chapa_Antivandalica"
        End With
    '============== ETIQUETA  =============================    
        With Me.OleObjects("ClaseETQ").Object
            .Clear
            .AddItem "Etiqueta"
            .AddItem "Linea de Producto"
            .AddItem "Logo de clientes"
        End With
    '============== COTAS  =============================
        With Me.OleObjects("CotasDIBUJO").Object
            .Clear
            .AddItem "Ancho: 200mm"
            .AddItem "Ancho: 230mm"
            .AddItem "Ancho: 400mm"
            .AddItem "Ancho: 430mm"
            .AddItem "Ancho: 720mm"
            .AddItem "Ancho: 750mm"
            .AddItem "Ancho: 980mm"
            .AddItem "Ancho: 1180mm"
            .AddItem "Ancho: 1380mm"
            .AddItem "Altura: 1600mm"
            .AddItem "Altura: 1800mm"
            .AddItem "Altura: 2000mm"
            .AddItem "Division Tabelero"
            .AddItem "Corte Tren"
            .AddItem "Continuacion Tren"
        End With
    '============== COLORES  =============================   
        'Me.oleObjects("ColorPTD").Object.Value = Color
        With Me.OLEObjects("ColorConf").Object
            .Clear
            .AddItem ""
            .AddItem "RAL 7035"
            .AddItem "RAL 7032"
            .AddItem "RAL 9003"
            .AddItem "RAL 9004"
            .AddItem "Naranja"
            .AddItem "Amarillo"
        End With
    '============== CONMUTADORES =======================
        With Me.OLEObjects("TipoUNCOM").Object 
            .Clear
            .AddItem "SFI - Frontal Interno"
            .AddItem "SFC - Frontal Compacto"
            .AddItem "SFA - Fijo Atornillado"
        End With 
        With Me.OLEObjects("CorrienteCOM").Object  
            .Clear
            .AddItem "25A"
            .AddItem "63A"
            .AddItem "125A"
        End With
        with Me.OLEObjects("OrientacionCOM").Object
            .Clear
            .AddItem "Vertical"
        end with 
    '============== TRANSFORMADORES ============================
        With Me.OLEObjects("UnidadTRF").Object 
            .Clear
            .Additem "SFA - Fijo Atornillado"
        End With 
        With Me.OLEObjects("TallaTranf").Object
            .Clear
            .AddItem "0.5_2kVA"
            .AddItem "3_5kVA"
            .AddItem "10_50kVA"
            .AddItem "75kVA"
        End With   
    '============== FLANGE =============================
        With Me.OLEObjects("TipoUnidadFlange").Object 
            .Clear
            .AddItem "SFI - Frontal Interno"
            .AddItem "SFA - Fijo Atornillado"
        End With  
        With Me.OLEObjects("AnchoFlange").Object
            .Clear
            .AddItem "400"
            .AddItem "720"
        End With       
END Sub
'--- Llena un ComboBox ActiveX a partir de una cadena separada por comas
'----------------------------------------------------------------------
' AYUDA: llena un combo a partir de un texto separado por comas.
' Ej: LlenarCombo miCombo, "1800,2000"  -> deja las opciones 1800 y 2000.
' Ignora los espacios y los elementos vacios. Si queda una sola opcion,
' la deja seleccionada.
'----------------------------------------------------------------------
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
'----------------------------------------------------------------------
' Lee los datos generales del tablero desde las celdas de esta hoja:
'   A1 = alturas,  A2 = anchos,  A4 = IP,  A5 = anchos de unidades lisas
' y con ellos llena las listas de Altura y Ancho de la envolvente y la
' lista de Ancho de las unidades lisas.
'----------------------------------------------------------------------
Public sub Extraer_datos()
    ' EXTRAER DATOS DE DIMENSIONES
    Altura = CStr(Me.Range("A1").Value)
    Ancho = CStr(Me.Range("A2").Value)
    IP = CStr(Me.Range("A4").Value)
    AnchoLISAS= CStr(Me.Range("A5").Value)

    LlenarCombo Me.OLEObjects("AlturaENV").Object, Altura
    LlenarCombo Me.OLEObjects("AnchoENV").Object, Ancho
    LlenarCombo Me.OLEObjects("AnchoLSS").Object, AnchoLISAS
    'msgbox MenuUnidades
    
End Sub
'######################################################################
'#  PARTE 3: BOTONES QUE ARMAN EL CODIGO Y COPIAN EL DIBUJO
'#
'#  COMO FUNCIONAN LOS BOTONES (todos siguen los mismos pasos):
'#   1. 'celda' = celda de la hoja DISENO donde se pegara el dibujo.
'#   2. Se borra la zona de vista previa NP82:QJ182 de DISENO.
'#   3. Se lee lo que el usuario eligio en cada lista (dato1, dato2...).
'#   4. Las opciones largas se cambian por abreviaturas
'#      (ej: "SFI - Frontal Interno" -> "SFI", "Horizontal" -> "H").
'#   5. Se unen las piezas y se forma el CODIGO del dibujo.
'#   6. MoverBloque (en Modulo1) busca en la hoja de biblioteca un rango
'#      con nombre igual a ese codigo y lo copia a DISENO.
'#      Si el codigo no existe en la biblioteca, sale un mensaje de error
'#      con el codigo, asi se puede revisar que falta.
'#
'#  IMPORTANTE: el codigo que se arma debe coincidir EXACTO con el nombre
'#  del rango en la hoja de biblioteca. Si se cambia una abreviatura aqui,
'#  hay que cambiar tambien los nombres en la biblioteca.
'######################################################################
'----------------------------------------------------------------------
' BOTON ENVOLVENTE (la caja/gabinete del tablero).
' Codigo: EFM_ + Altura + X + Ancho          Ej: EFM_2000X800
' Biblioteca: hoja ENVOLVENTES.   Destino: DISENO!NS82
'----------------------------------------------------------------------
Public sub Envolventes()
    '========================
        celda = "NS82"
        thisWorkbook.Sheets("DISENO").Range("NP82:QJ182").Clear
        Set wsActual = thisWorkbook.Sheets("DISENO")
    '========================
    dim dato1 as string, dato2 as string
    dato1 = Me.OleObjects("AlturaENV").Object.Value
    dato2 = Me.OleObjects("AnchoENV").Object.Value
    ResultadoENV= "EFM_" & dato1 & "X" & dato2
    MoverBloque ResultadoENV,"ENVOLVENTES", wsActual, celda
End sub
'----------------------------------------------------------------------
' BOTON UNIDAD FUNCIONAL (modulo con interruptor).
' Codigo: Tipo + Frame + Mando + X + Medida + Orientacion + Conexion
'   Tipo:        SFI_, SFC_, SIA_, SFA_
'   Mando:       To = Toggle, P = Prolongado, M = Motorizado
'   Orientacion: H, HC, V, VE, VC
'   Conexion:    _NA = Superior, _IZ = Izquierda, _DR = Derecha
' Ej: SFI_NSX250ToX720H_DR
' Biblioteca: hoja UF-SFI.   Destino: DISENO!NS132
'----------------------------------------------------------------------
Public sub UnidadesFuncionales()
    '========================
        celda = "NS132"
        thisWorkbook.Sheets("DISENO").Range("NP82:QJ182").Clear
        Set wsActual = thisWorkbook.Sheets("DISENO")
    '========================
    Dim dato1 As String, dato2 As String, dato3 As String, dato4 As String
    dim dato5 as string, dato6 as string

    dato1 = Me.OleObjects("TipoUF").Object.Value
    select case dato1
        case "SFI - Frontal Interno": dato1 = "SFI_"
        Case "SFC - Frontal Compacto": dato1 = "SFC_"
        Case "SIA - Integral Abatible": dato1 = "SIA_"
        case "SFA - Fijo Atornillado": dato1 = "SFA_"
    end select
    dato2 = Me.OleObjects("FrameUF").Object.Value   
    dato3 = Me.OleObjects("MedidaUF").Object.Value
    dato4 = Me.OleObjects("OrientacionUF").Object.Value
    select case dato4
        case "Horizontal": dato4 = "H"
        case "H.Compuesta": dato4 = "HC"
        case "Vertical": dato4 = "V"
        case "V.Extendida": dato4 = "VE"
        case "V.Compacta": dato4 = "VC"
    end select 
    dato5 = Me.OleObjects("ConexionUF").Object.Value
    select case dato5
        case "Superior": dato5 = "_NA"
        case "Izquierda": dato5 = "_IZ"
        case "Derecha": dato5 = "_DR"
    END SELECT
    dato6 = Me.OleObjects("MandoUF").Object.Value   
    Select case dato6
        case "Toggle": dato6 = "To" 
        case "Prolongado": dato6 = "P"
        case "Motorizado": dato6 = "M"
    End Select

    ResultadoUF= dato1 & dato2 & dato6 & "X" & dato3 & dato4 & dato5
    'msgbox ResultadoUF
    MoverBloque ResultadoUF,"UF-SFI", wsActual, celda
end sub    
'----------------------------------------------------------------------
' BOTON UNIDAD LISA (modulo vacio / tapa ciega).
' Codigo: Tipo + Ancho + X + Unidades        Ej: SFI400X5u
' (Para SIC se agrega un guion bajo: SIC_400X5u)
' Biblioteca: hoja LISAS.   Destino: DISENO!NS132
'----------------------------------------------------------------------
Public sub Unidades_funcionales_lisas()
    '========================
        celda = "NS132"
        thisWorkbook.Sheets("DISENO").Range("NP82:QJ182").Clear
        Set wsActual = thisWorkbook.Sheets("DISENO")
    '========================
    dim dato1 as string, dato2 as string, dato3 as string
    dato1 = Me.OleObjects("TipoLSS").Object.Value
    select case dato1
        case "SFI - Frontal Interno": dato1 = "SFI"
        Case "SFC - Frontal Compacto": dato1 = "SFC"
        Case "SIA - Integral Abatible": dato1 = "SIA"
        case "SFA - Fijo Atornillado": dato1 = "SFA"
        case "SIC - Placa de Control": dato1 = "SIC_"
    End select
    dato3 = Me.OleObjects("UnidadesLSS").Object.Value
    dato2 = Me.OleObjects("AnchoLSS").Object.Value
    ResultadoLSS= dato1 & dato2 & "X" & dato3
    MoverBloque ResultadoLSS,"LISAS", wsActual, celda
End sub
'----------------------------------------------------------------------
' BOTON CONTACTORES.
' Codigo: UN_ + Equipo + _ + Vista + X + Tamano
'   Equipo: Cont = Contactores, MBXAUNIT = A-Unit
'   Vista:  FM = con frente muerto, SFM = sin frente muerto
'   Tamano: T1_2 = Talla 1-2, T1_3 = Talla 3, 4u
' Ej: UN_Cont_FMXT1_2
' Si falta alguna seleccion, muestra un aviso y no hace nada.
' Biblioteca: hoja Ufuncionales.   Destino: DISENO!NS132
'----------------------------------------------------------------------
Public Sub Contactores()
    '========================
        celda = "NS132"
        thisWorkbook.Sheets("DISENO").Range("NP82:QJ182").Clear
        Set wsActual = thisWorkbook.Sheets("DISENO")
    '========================
    Select Case CStr(Me.OLEObjects("EquipoCT").Object.Value & "")
        Case "A-Unit (Barra + Mini)": dato1 = "MBXAUNIT"
        Case "Contactores":           dato1 = "Cont"
    End Select
    Select Case CStr(Me.OLEObjects("TamañoCT").Object.Value & "")
        Case "Talla 1-2": dato2 = "T1_2"
        Case "Talla 3":   dato2 = "T1_3"
        Case "4u":        dato2 = "4u"      ' <-- faltaba
    End Select
    Select Case CStr(Me.OLEObjects("VistaCT").Object.Value & "")
        Case "Con frente muerto": dato3 = "FM"
        Case "Sin frente muerto": dato3 = "SFM"
    End Select
    If dato1 = "" Or dato2 = "" Or dato3 = "" Then
        MsgBox "Faltan selecciones en Equipo, Tamaño o Vista.", vbExclamation
        Exit Sub
    End If

    ResultadoCT = "UN_" & dato1 & "_" & dato3 & "X" & dato2
    MoverBloque ResultadoCT, "Ufuncionales", wsActual, celda
End Sub
'----------------------------------------------------------------------
' BOTON DPS (proteccion contra sobretensiones).
' Codigo: Tipo + Fabricante + X + Ancho + _ + Equipo + Mando
'   Tipo: SFC_D (para SFI y SFC), SIA_D
'   Fabricante: CI = Citel, HW = HWA, CP = Ciprotec,
'               SE = Schneider Electric, PC = Phoenix Contact
'   Mando: To = Toggle, P = Prolongado
' Ej: SFC_DCIX400_NSX100To
' Biblioteca: hoja DPS.   Destino: DISENO!NS132
'----------------------------------------------------------------------
Public sub DPS()
    '========================
        celda = "NS132"
        thisWorkbook.Sheets("DISENO").Range("NP82:QJ182").Clear
        Set wsActual = thisWorkbook.Sheets("DISENO")
    '========================
    dim dato1 as string, dato2 as string, dato3 as string, dato4 as string, dato5 as string
    dato1 = Me.OleObjects("TipoUNDPS").Object.Value
    Select case dato1
        case "SFI - Frontal Interno": dato1 = "SFC_D"
        case "SFC - Frontal Compacto": dato1 = "SFC_D"
        Case "SIA - Integral Abatible": dato1 = "SIA_D"
    End Select
    dato2 = Me.OleObjects("FabriUNDPS").Object.Value
    Select case dato2
        case "Citel": dato2 = "CI"
        case "HWA": dato2 = "HW"
        case "Ciprotec": dato2 = "CP"
        case "Schneider Electric": dato2 = "SE"
        case "Phoenix Contac": dato2 = "PC"
    End Select
    dato3 = Me.OleObjects("AnchoDPS").Object.Value
    dato4 = Me.OleObjects("EquipoDPS").Object.Value
    dato5 = Me.OleObjects("MandoDPS").Object.Value
    Select case dato5
        case "Toggle": dato5 = "To"
        case "Prolongado": dato5 = "P"
    End Select

    ResultadoDPS= dato1 & dato2 & "X" & dato3 & "_" & dato4 &  dato5
    MoverBloque ResultadoDPS,"DPS", wsActual, celda
End sub
'----------------------------------------------------------------------
' BOTON EQUIPOS DE CONTROL (medidores, HMI, controladores...).
' Codigo: SFI_ + Equipo + _ + Medida          Ej: SFI_PM_400
' Biblioteca: hoja UCONTROL.   Destino: DISENO!NS132
'----------------------------------------------------------------------
Public sub Equipos_Control()
    '========================
        celda = "NS132"
        thisWorkbook.Sheets("DISENO").Range("NP82:QJ182").Clear
        Set wsActual = thisWorkbook.Sheets("DISENO")
    '========================
    dim dato1 as string, dato2 as string
    dato1 = Me.OleObjects("EquipoCTR").Object.Value
    dato2 = Me.OleObjects("MedidasCTR").Object.Value
    ResultadoCT = "SFI_" &dato1 & "_" & dato2
    MoverBloque ResultadoCT,"UCONTROL", wsActual, celda
End sub
'----------------------------------------------------------------------
' BOTON ACCESORIOS DE CONTROL (clavijas, pilotos, selectores...).
' Codigo: AC_ + Elemento + _ + Vista
'   Vista: DA/DC = Derecha Abierta/Cerrada, IA/IC = Izquierda Abierta/Cerrada
' Ej: AC_ClavijaRoja_DA
' Biblioteca: hoja UCONTROL.   Destino: DISENO!NS132
'----------------------------------------------------------------------
Public sub Accesorios_CTR()
    '========================
        celda = "NS132"
        thisWorkbook.Sheets("DISENO").Range("NP82:QJ182").Clear
        Set wsActual = thisWorkbook.Sheets("DISENO")
    '========================
    dim dato1 as string, dato2 as string
    dato1 = Me.OleObjects("ElementoCTR").Object.Value
    dato2 = Me.OleObjects("vistaACCCTR").Object.Value
    Select case dato2
        case "Derecha_Abierta": dato2 = "DA"
        case "Derecha_Cerrada": dato2 = "DC"
        case "Izquierda_Abierta": dato2 = "IA"
        case "Izquierda_Cerrada": dato2 = "IC"
    End Select

    ResultadoACC = "AC_" & dato1 & "_" & dato2
    MoverBloque ResultadoACC,"UCONTROL", wsActual, celda
End sub
'----------------------------------------------------------------------
' BOTON UNIDADES ETO (unidades especiales hechas a pedido).
' Codigo: ETO + Ancho + X + Unidades          Ej: ETO400X5u
' Biblioteca: hoja ETO_SFC_SFI.   Destino: DISENO!NS132
'----------------------------------------------------------------------
Public sub Unidades_ETO()
    '========================
        celda = "NS132"
        thisWorkbook.Sheets("DISENO").Range("NP82:QJ182").Clear
        Set wsActual = thisWorkbook.Sheets("DISENO")
    '========================
    dim dato1 as string, dato2 as string

    dato1 = Me.OleObjects("Ancho_ETO").Object.Value
    dato2 = Me.OleObjects("Unidades_ETO").Object.Value

    ResultadoETO= "ETO" & dato1 & "X" & dato2 
    MoverBloque ResultadoETO,"ETO_SFC_SFI", wsActual, celda
End sub
'----------------------------------------------------------------------
' BOTON EQUIPO INDIVIDUAL (contactor, amperimetro, voltimetro...).
' Codigo: EQ_ + Equipo                        Ej: EQ_Contactor
' Biblioteca: hoja UCONTROL.   Destino: DISENO!NS132
'----------------------------------------------------------------------
Public sub Equipo_Individual()
    '========================
        celda = "NS132" 
        thisWorkbook.Sheets("DISENO").Range("NP82:QJ182").Clear
        Set wsActual = thisWorkbook.Sheets("DISENO")
    '========================
    dim dato1 as string
    dato1 = Me.OleObjects("EquipoIND").Object.Value
    ResultadoEQ = "EQ_" & dato1
    MoverBloque ResultadoEQ,"UCONTROL", wsActual, celda
End sub
'----------------------------------------------------------------------
' BOTON SERVICIOS AUXILIARES.
'   A-Unit:   AU_ + Equipo                          Ej: AU_Switch
'   Cubiculo: CB_ + Equipo + X + Ancho + _ + Unidades Ej: CB_BusBarX400_NA
' Los nombres con espacios se escriben juntos (Cambio Tension ->
' CambioTension, Pont I/O -> PontI_O).
' Biblioteca: hoja SERVICIOS.   Destino: DISENO!NS132
'----------------------------------------------------------------------
Public sub Servicios_Auxiliares()
    '========================
        celda = "NS132"
        thisWorkbook.Sheets("DISENO").Range("NP82:QJ182").Clear
        Set wsActual = thisWorkbook.Sheets("DISENO")
    '========================
    dim dato1 as string, dato2 as string, dato3 as string, dato4 as string
    dato1 = Me.OleObjects("MontajeSV").Object.Value
    select case dato1
        case "A-Unit": dato1 = "AU_"
        case "Cubiculo": dato1 = "CB_"
    End select
    dato2 = Me.OleObjects("EquipoSV").Object.Value
    select case dato2
        case "Cambio Tension": dato2 = "CambioTension"
        case "Pont I/O": dato2 = "PontI_O"
        case "Toma Corriente": dato2 = "TomaCorriente"
    end select    
    dato3 = Me.OleObjects("AnchoSV").Object.Value
    dato4 = Me.OleObjects("UnidadesSV").Object.Value
    IF dato1 ="AU_" THEN
        ResultadoSV= dato1 & dato2
    ELSE 
        ResultadoSV= dato1 & dato2 & "X" & dato3 & "_" & dato4
    END IF    
    MoverBloque ResultadoSV,"SERVICIOS", wsActual, celda 
End sub
'----------------------------------------------------------------------
' BOTON PLACAS DE CONTROL.
' Codigo: PCTR_X + Tamano + X + Vista + _ + Equipo + X + Disponibilidad
'   Tamano: PQ = Pequena, MD = Mediana, GD = Grande
'   Vista:  FR = Frontal, LT = Lateral
'   Disponibilidad: EXT, INT, 5P...14P (pasos) o NA
' Ej: PCTR_XPQXFR_PMXNA
' Biblioteca: hoja SERVICIOS.   Destino: DISENO!NS132
'----------------------------------------------------------------------
Public sub Placas_Control()
    '========================
        celda = "NS132"
        thisWorkbook.Sheets("DISENO").Range("NP82:QJ182").Clear
        Set wsActual = thisWorkbook.Sheets("DISENO")
    '========================
    dim dato1 as string, dato2 as string, dato3 as string, dato4 as string
    dato1 = Me.OleObjects("TamanoPC").Object.Value
    select case dato1 
        case "Pequeña": dato1 = "PQ"
        case "Grande": dato1 = "GD"
        case "Mediana": dato1 = "MD"
    end select
    dato2 = Me.OleObjects("VistaPC").Object.Value  
    select case dato2
        case "Frontal": dato2 = "FR"  
        case "Lateral": dato2 = "LT"
    end select
    dato3 = Me.OleObjects("EquipoPC").Object.Value   
    Select case dato3
        case "ATS PREMIUM": dato3 = "ATSPREMIUM" 
        case "ATS ESTANDAR": dato3 = "ATSESTANDAR"
        case "ATS BASICA": dato3 = "ATSBASICA"
    End Select
    dato4 = Me.OleObjects("DisponibilidadPC").Object.Value
    select case dato4
        case "Externa":  dato4 = "EXT"
        case "Interna":  dato4 = "INT"
        case "5 Pasos":  dato4 = "5P"
        case "6 Pasos":  dato4 = "6P"
        case "7 Pasos":  dato4 = "7P"
        case "8 Pasos":  dato4 = "8P"
        case "9 Pasos":  dato4 = "9P"
        case "10 Pasos": dato4 = "10P"
        case "11 Pasos": dato4 = "11P"
        case "12 Pasos": dato4 = "12P"
        casE "13 Pasos": dato4 = "13P"
        case "14 Pasos": dato4 = "14P"
    End select    
    ResultadoPC= "PCTR_X" & dato1 & "X" & dato2 & "_" & dato3 & "X" & dato4    
    MoverBloque ResultadoPC,"SERVICIOS", wsActual, celda
End sub
'----------------------------------------------------------------------
' BOTON COMPENSACION (bancos de condensadores).
' Codigo: UNC_ + Equipo + X + Medida + X + Unidad
' Ej: UNC_Botellas_GrandesX720X12
' Biblioteca: hoja COMPENSACION.   Destino: DISENO!NU107
'----------------------------------------------------------------------
Public sub Compensacion()
    '========================
        celda = "NU107"
        thisWorkbook.Sheets("DISENO").Range("NP82:QJ182").Clear
        Set wsActual = thisWorkbook.Sheets("DISENO")
    '========================
    Dim dato1 As String, dato2 As String, dato3 As String
    dato1 = Me.OleObjects("EquipoCOM").Object.Value
    dato2 = Me.OleObjects("MedidaCOM").Object.Value
    dato3 = Me.OleObjects("UnidadCOM").Object.Value
    ResultadoCOM = "UNC_" & dato1 & "X" & dato2 & "X" & dato3
    MoverBloque ResultadoCOM,"COMPENSACION", wsActual, celda
End sub
'----------------------------------------------------------------------
' BOTON BARRAJE.
' Codigo: Orientacion + X + Medida + X + Amperaje
'   Orientacion: HBB = Horizontal Bus Bar, HTN = Horizontal Tierra Neutro,
'                VBB = Vertical Bus Bar
' Ej: HBBX400X400A
' Biblioteca: hoja BARRAJE.   Destino: DISENO!NQ96
'----------------------------------------------------------------------
Public sub BARRAS()
    '========================
        celda = "NQ96"
        thisWorkbook.Sheets("DISENO").Range("NP82:QJ182").Clear
        Set wsActual = thisWorkbook.Sheets("DISENO")
    '========================
    Dim dato1 As String, dato2 As String, dato3 As String
    dato1 = Me.OleObjects("OrientacionBRR").Object.Value
    Select case dato1
        case "Horizontal Bus Bar": dato1 = "HBB"
        Case "Horizontal Tierra Neutro": dato1 = "HTN"
        case "Vertical Bus Bar": dato1 = "VBB"
    End Select
    dato2 = Me.OleObjects("AmperajeBRR").Object.Value
    dato3 = Me.OleObjects("MedidaBRR").Object.Value
    ResultadoBAR = dato1 & "X" & dato3 & "X" & dato2
    MoverBloque ResultadoBAR,"BARRAJE", wsActual, celda
End sub
'----------------------------------------------------------------------
' BOTON FLANGE (tapa con perforacion para entrada de cables).
' Codigo: Tipo + _FX + Ancho                  Ej: SFI_FX400
' Biblioteca: hoja Flange.   Destino: DISENO!NQ96
'----------------------------------------------------------------------
Public Sub Flanges()
    Dim wsActual As Worksheet, Celda As String
    Dim dato1 As String, dato2 As String

    '========================
        celda = "NQ96"
        thisWorkbook.Sheets("DISENO").Range("NP82:QJ182").Clear
        Set wsActual = thisWorkbook.Sheets("DISENO")
    '========================
    dato1 = Me.OleObjects("TipoUnidadFlange").Object.Value
    Select Case dato1
        Case "SFI - Frontal Interno":  dato1 = "SFI"
        Case "SFA - Fijo Atornillado": dato1 = "SFA"
    End Select
    dato2 = Me.OleObjects("AnchoFlange").Object.Value
    
    ResultadoFLG =  dato1 & "_FX" & dato2
    MoverBloque ResultadoFLG, "Flange", wsActual, Celda
    Application.ScreenUpdating = True
End Sub
'----------------------------------------------------------------------
' BOTON TRANSFERENCIA.
' Codigo: Tipo + _UT_ + Equipo + Mando + X + Orientacion + X + Ancho + X + Conexion
'   Mando: MN = Manual, M = Motorizado
'   Orientacion: H / V      Conexion: SUP = Superior, NA
' Ej: SFI_UT_NSX250MNXVX720XSUP
' Biblioteca: hoja ATS_SFI.   Destino: DISENO!NU127
'----------------------------------------------------------------------
Public sub Transferencia()
    '========================
        celda = "NU127"
        thisWorkbook.Sheets("DISENO").Range("NP82:QJ182").Clear
        Set wsActual = thisWorkbook.Sheets("DISENO")
    '========================
    Dim dato1 As String, dato2 As String, dato3 As String, dato4 As String, dato5 As String, dato6 As String
    dato1 = Me.OleObjects("TipoUnidadTRF").Object.Value
    Select case dato1
        case "SFI - Frontal Interno": dato1 = "SFI"
    End Select
    dato2 = Me.OleObjects("OrientacionTRF").Object.Value
    Select case dato2
        case "Horizontal": dato2 = "H"
        Case "Vertical": dato2 = "V"
    End Select
    dato3 = Me.OleObjects("MandoTFF").Object.Value
    select case dato3
        case "Manual": dato3 = "MN"
        case "Motorizado": dato3 = "M"
    end select
    dato4 = Me.OleObjects("AnchoTFR").Object.Value
    dato5 = Me.OleObjects("ConexionTRF").Object.Value
    select case dato5
        case "Superior": dato5 = "SUP"
        case "NA": dato5 = "NA"
    end select
    dato6 = Me.OleObjects("EquipoTRF").Object.Value

    ResultadoTRF = dato1 & "_UT_" & dato6 & dato3 & "X" & dato2 & "X" & dato4 & "X" & dato5
    
    MoverBloque ResultadoTRF,"ATS_SFI", wsActual, celda

End sub
'----------------------------------------------------------------------
' BOTON CONMUTADORAS.
' Codigo: Tipo + _ + Corriente + _ + Equipo + ToX720 + Orientacion
'   Corriente: C25A, C63A, C125A
' Ej: SFI_C63A_EZC100ToX720V
' Biblioteca: hoja Conmutadora.   Destino: DISENO!NS113
'----------------------------------------------------------------------
Public sub Conmutadores()
    '========================
        celda = "NS113"
        thisWorkbook.Sheets("DISENO").Range("NP82:QJ182").Clear
        Set wsActual = thisWorkbook.Sheets("DISENO")
    '========================
    Dim dato1 As String, dato2 As String, dato3 As String, dato4 As String
    dato1 = Me.OleObjects("TipoUNCOM").Object.Value
    select case dato1
        case "SFI - Frontal Interno": dato1 = "SFI"
        case "SIA - Integral Abatible": dato1 = "SIA"
        case "SFA - Fijo Atornillado": dato1 = "SFA"
    end select
    dato2 = Me.OleObjects("CorrienteCOM").Object.Value
    select case dato2
        case "25A": dato2 = "C25A"
        case "63A": dato2 = "C63A"
        case "125A": dato2 = "C125A"
    End select
    dato3 = Me.OleObjects("EquipoCOMT").Object.Value 
    dato4 = Me.OleObjects("OrientacionCOM").Object.Value   
    select case dato4
        case "Vertical": dato4 = "V"
    end select 
    ResultadoCOMT= dato1 & "_" & dato2 & "_" & dato3 & "ToX720" & dato4
    MoverBloque ResultadoCOMT,"Conmutadora", wsActual, celda
End Sub
'----------------------------------------------------------------------
' BOTON TRANSFORMADORES.
' Codigo: Tipo + _TR + Talla + X + Ancho      Ej: SFA_TR3_5kVAX400
' Biblioteca: hoja TRAFO.   Destino: DISENO!NQ99
'----------------------------------------------------------------------
Public Sub Transformadores()
    Dim wsActual As Worksheet, Celda As String
    Dim dato1 As String, dato2 As String, dato3 As String
    '========================
        celda = "NQ99"
        thisWorkbook.Sheets("DISENO").Range("NP82:QJ182").Clear
        Set wsActual = thisWorkbook.Sheets("DISENO")
    '========================
    dato1 =Me.OleObjects("UnidadTRF").Object.Value
    select Case dato1
        Case "SFA - Fijo Atornillado": dato1 = "SFA"
    End Select
    dato2 = Me.OleObjects("TallaTranf").Object.Value
    dato3 = Me.OleObjects("AnchoTRF").Object.Value
   
    ResultadoTFM = dato1 & "_TR" & dato2 & "X" & dato3
    MoverBloque ResultadoTFM, "TRAFO", wsActual, Celda
    Application.ScreenUpdating = True
End Sub  
'----------------------------------------------------------------------
' BOTON ACCESORIOS MTM (techos, cancamos, habladores, celosias...).
' Codigo: ACC_ + Tipo + X + Medida            Ej: ACC_Techo_FrontalX400
' Biblioteca: hoja "ACCESOSRIOS MTM" (asi esta escrito el nombre).
' Destino: DISENO!NS104
'----------------------------------------------------------------------
Public sub ACESORIOS_MTM()
    '========================
        celda = "NS104"
        thisWorkbook.Sheets("DISENO").Range("NP82:QJ182").Clear
        Set wsActual = thisWorkbook.Sheets("DISENO")
    '========================
    Dim dato1 As String, dato2 As String
    dato1 = Me.OleObjects("TipoACC").Object.Value
    dato2 = Me.OleObjects("MedidaACC").Object.Value
    ResultadoACM = "ACC_" & dato1 & "X" & dato2
    MoverBloque ResultadoACM,"ACCESOSRIOS MTM", wsActual, celda
End sub
'----------------------------------------------------------------------
' BOTON ETIQUETAS.
'   Etiqueta:          E_ + Tipo + X + Tamano   Ej: E_Codigo_QRX1
'                      (Tamano: 1 = Pequeno, 2 = Mediano, 3 = Grande)
'   Linea de Producto: L_ + Tipo + X + Color    Ej: L_G_FlexXGris
'   Logo de clientes:  LC_ + Cliente            Ej: LC_Ecopetrol
' Biblioteca: hoja ETIQUETAS.   Destino: DISENO!NS104
'----------------------------------------------------------------------
Public sub  ETIQUETAS()
    '========================
        celda = "NS104"
        thisWorkbook.Sheets("DISENO").Range("NP82:QJ182").Clear
        Set wsActual = thisWorkbook.Sheets("DISENO")
    '========================
    Dim dato1 As String, dato2 As String, dato3 As String
    dato2 = Me.OleObjects("Dato3ETQ").Object.Value
    select case dato2
        case "Pequeno": dato2 = "1"
        case "Mediano": dato2 = "2"
        case "Grande": dato2 = "3"
    end select
    dato1 = Me.OleObjects("ClaseETQ").Object.Value
    dato3 = Me.OleObjects("TipoETQ").Object.Value
    Select case dato1
        case "Etiqueta"
            dato1 = "E_"
            ResultadoETQ = dato1 & dato3 & "X" & dato2

        case "Linea de Producto"
            dato1 = "L_"
            ResultadoETQ = dato1 & dato3 & "X" & dato2 

        case "Logo de clientes": dato1 = "LC_"
            ResultadoETQ = dato1  & dato3
    End Select
    MoverBloque ResultadoETQ,"ETIQUETAS", wsActual, celda
End sub
'----------------------------------------------------------------------
' BOTON COTAS (medidas que se dibujan en el plano).
' Convierte la opcion elegida en su codigo:
'   "Ancho: 400mm" -> C_400,  "Altura: 2000mm" -> C_2000,
'   "Corte Tren" -> Corte_Tren, etc.
' Biblioteca: hoja COTAS.   Destino: DISENO!NS104
'----------------------------------------------------------------------
public sub COTAS()
    '========================
        celda = "NS104"
        thisWorkbook.Sheets("DISENO").Range("NP82:QJ182").Clear
        Set wsActual = thisWorkbook.Sheets("DISENO")
    '========================
    Dim dato1 As String
    dato1 = Me.OleObjects("CotasDIBUJO").Object.Value
    Select case dato1
        case "Ancho: 200mm": dato1 = "C_200"
        case "Ancho: 230mm": dato1 = "C_230"
        case "Ancho: 400mm": dato1 = "C_400"
        case "Ancho: 430mm": dato1 = "C_430"
        case "Ancho: 720mm": dato1 = "C_720"
        case "Ancho: 750mm": dato1 = "C_750"
        case "Ancho: 980mm": dato1 = "C_980"
        case "Ancho: 1180mm": dato1 = "C_1180"
        case "Ancho: 1380mm": dato1 = "C_1380"
        case "Altura: 1600mm": dato1 = "C_1600"
        case "Altura: 1800mm": dato1 = "C_1800"
        case "Altura: 2000mm": dato1 = "C_2000"
        case "Division Tabelero": dato1 = "Division"
        case "Corte Tren": dato1 = "Corte_Tren"
        case "Continuacion Tren": dato1 = "Continuidad_Tren"
    end select
    ResultadoCOT = dato1
    MoverBloque ResultadoCOT,"COTAS", wsActual, celda
End sub
'----------------------------------------------------------------------
' BOTON CAMBIAR COLOR DEL TABLERO (vista frontal en la hoja DISENO).
' 1. Lee el color elegido en la lista ColorConf (RAL 7035, RAL 7032,
'    RAL 9003, RAL 9004, Naranja o Amarillo).
' 2. Recorre una por una las celdas de DISENO!BZ57:MY155.
' 3. Si la celda esta pintada con alguno de los OTROS colores de tablero,
'    la repinta con el color elegido. Las celdas de cualquier otro color
'    (lineas, textos, equipos) NO se tocan.
' Colores usados (rojo, verde, azul):
'   RAL 7035 = 197,199,196   RAL 7032 = 181,176,161   RAL 9003 = 236,236,231
'   RAL 9004 = 43,43,44      Naranja  = 201,133,12    Amarillo = 235,198,21
'   Tambien se reconocen como color de tablero 244,244,244 y 181,184,177.
' Al terminar muestra el mensaje "Proceso Finalizado con Exito".
' Nota: recorre muchas celdas, por eso puede tardar unos segundos.
'----------------------------------------------------------------------
Public Sub Cambiodecolor() 'Vista frontal
    Dim ws As Worksheet
    Dim celda As Range
    Dim valorColor As String
    Dim colorDestino As Long
    
    ' Obtener el valor del color desde la portada
    valorColor = Me.OLEObjects("ColorConf").Object.Value
    Set ws = ThisWorkbook.Sheets("DISENO")
    ' Definir color destino según el valor
    Select Case valorColor
        Case "RAL 7035": colorDestino = RGB(197, 199, 196)
        Case "RAL 7032": colorDestino = RGB(181, 176, 161)
        Case "RAL 9003": colorDestino = RGB(236, 236, 231)
        Case "RAL 9004": colorDestino = RGB(43, 43, 44)
        Case "Naranja" : colorDestino= RGB(201,133,12)
        Case "Amarillo": colorDestino =RGB(235,198,21)
    End Select
    
    ' Recorrer el rango y cambiar solo los colores específicos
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
    
    MSGBox "Proceso Finalizado con Exito", vbInformation, "Cambio de Color"
End Sub

