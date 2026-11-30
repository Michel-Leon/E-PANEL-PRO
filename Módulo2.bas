Attribute VB_Name = "M�dulo2"
'=================================
'ESCRIBIR CARACTERISTIOCAS DEL PRODUCTO
'=================================
public MenuUnidades as string
Public sub Escribir_caracteristicas_TD()
  dim wsActual As Worksheet
  set  wsActual = thisWorkbook.Sheets("INICIO")
    With wsActual
      .Range("A1").value = "true"
      .Range("DK89").value ="2200"
      .Range("DK97").value ="700,900,1100,1200,1300"
      .Range("DK105").value ="600,1100,1200"
      .Range("DK113").value ="Por definir"
      .Range("DK134").value ="4000"
      .Range("DK142").value ="Por definir"
    end with
  MenuUnidades = "Opcion0"
End sub 