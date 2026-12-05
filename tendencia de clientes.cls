VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Hoja4"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
'VARIABLES
Dim mes As String, Nombre_Archivo, Direccion_Cliente, Cliente_Tendencia, fila_Tabla, Nomb_HojaAnual, cadena_mes
Dim RANGO As Integer, fila, cont_mes, cont_cliente, cont_archivoDireccion, cadena_mesCliente
Dim wbArchivo_Cliente As Workbook, wbArchivo_Tendencia
Dim stopit As Boolean, stopit2, stopit3
Dim hora As Date
Dim wsTendencia As Excel.Worksheet, wsActualizacion, wsGrafCliente



'*******************//////////////////********** ACTUALIZAR TENDENCIA DE CLIENTES**********\\\\\\\\\\\\\\\\\******************


    'AL DAR CLICK EN Hoja/Pestaña ARRANCA EL PROGRAMA
    
Private Sub Worksheet_Activate()

   On Error GoTo 1
        
        Application.DisplayAlerts = False

        'CREACION DE REFERENCIAS A ARCHIVOS
        
        Set wsTendencia = Worksheets("Reporte de Clientes")
        Set wsActualizacion = Worksheets("ACTUALIZAR DATOS")
        Set wbArchivo_Tendencia = ThisWorkbook
        
        mes = InputBox("En que MES desea ingresar los datos", Cliente_Tendencia)
        
        If mes = "" Then GoTo 1 'Mal ingreso de mes
        
'************************** actualizar hasta que no haya más clientes en la lista******************************************
        'contador para lista de clientes
        cont_cliente = 2
        Cliente_Tendencia = wsTendencia.Range("A" & cont_cliente).Value  'Cliente en listado de tendencia "este documento"
        
        Do While wsTendencia.Range("A" & cont_cliente).Value <> ""
          
                'datos del cliente (direccion,nombre y grafica)
                
                Cliente_Tendencia = wsTendencia.Range("A" & cont_cliente).Value  'Cliente en listado de tendencia "este documento"
                
                'contador para datos del cliente
                
                cont_archivoDireccion = 2
                
                stopit2 = False
                                    
                Do While stopit2 <> True And wsActualizacion.Cells(cont_archivoDireccion, 1) <> ""
            
                                         'fila,columna
                    If Trim(wsTendencia.Cells(cont_cliente, 1) = wsActualizacion.Cells(cont_archivoDireccion, 1)) Then
                       
                       stopit2 = True
                       Direccion_Cliente = wsActualizacion.Range("C" & cont_archivoDireccion).Value
                       Nombre_Archivo = wsActualizacion.Range("b" & cont_archivoDireccion).Value
                       Nomb_HojaAnual = wsActualizacion.Range("d2").Value
                       
                       Application.StatusBar = String(30, ChrW(9609)) & " Extrayendo datos del cliente..." & Nombre_Archivo
                       
                       Application.DisplayAlerts = False
                       Set wbArchivo_Cliente = Workbooks.Open(Direccion_Cliente & "\" & Nombre_Archivo & ".xlsm", ReadOnly = True, Notify = False) 'Abre en modo solo lectura automaticamnete sin preguntar.
                       Set wsGrafCliente = Worksheets(Nomb_HojaAnual)
                        
                    Else: cont_archivoDireccion = cont_archivoDireccion + 1
                          
                    End If
                    
                Loop
                
                wbArchivo_Tendencia.Activate   'modificar segun nombre del archivo a activar.
               
                
'************************* BUSQUEDA DE MES EN ARCHIVO TENDENCIA*********************************
            'contador para mes
                cont_mes = 3
                stopit = False
                                    
                Do While stopit <> True And cont_mes < 15
                                         'fila,columna
                    If UCase((wsTendencia.Cells(1, cont_mes)) = UCase(mes)) Then        'convierte string en minusculas para comparacion
                       stopit = True
                        
                    Else: cont_mes = cont_mes + 1
                          
                    End If
                    
                Loop
If stopit = False Then GoTo 1 'Mal ingreso de mes

'************************* BUSQUEDA DE MES EN ARCHIVO DEL CLIENTE*********************************
            'contador para mes
                cont_mesCliente = 11
                stopit3 = False
                                    
                Do While stopit3 <> True And cont_mesCliente < 23
                    
                    cadena_mesCliente = Mid(wsGrafCliente.Cells(cont_mesCliente, 2), 1, 3)
                    
                                         'fila,columna
                    If UCase(cadena_mesCliente) = UCase(mes) Then
                       stopit3 = True
                       
                    Else: cont_mesCliente = cont_mesCliente + 1
                          
                    End If
                    
                Loop
                
'*********************** CAPTURA DE DATOS EN ARCHIVO TENDENCIA POR CLIENTE (extracion de datos del archivo del cliente)************************
            
                                'FILA,COLUMNA
                wsTendencia.Cells(cont_cliente, cont_mes) = wsGrafCliente.Range("n" & cont_mesCliente).Value        'facturacion total mes
                wsTendencia.Cells(cont_cliente + 1, cont_mes) = wsGrafCliente.Range("q" & cont_mesCliente).Value    '% utilidad estandar mes
                wsTendencia.Cells(cont_cliente + 2, cont_mes) = wsGrafCliente.Range("r" & cont_mesCliente).Value    '% utilidad mes
                wsTendencia.Cells(cont_cliente + 3, cont_mes) = wsGrafCliente.Range("p" & cont_mesCliente).Value    'Margen Real
                wsTendencia.Cells(cont_cliente + 4, cont_mes) = wsGrafCliente.Range("o" & cont_mesCliente).Value    'Margen estandar
                wsTendencia.Cells(cont_cliente + 5, cont_mes) = wsGrafCliente.Range("m" & cont_mesCliente).Value    'facturacion mes
                
                wsTendencia.Cells(cont_cliente, "O") = wsGrafCliente.Range("l6").Value                          'facturacion total anual
                wsTendencia.Cells(cont_cliente + 1, "O") = wsGrafCliente.Range("O6").Value                      '% utilidad anual estandar anual
                wsTendencia.Cells(cont_cliente + 2, "O") = wsGrafCliente.Range("p6").Value                      '% utilidad anual
                wsTendencia.Cells(cont_cliente + 3, "O") = wsGrafCliente.Range("n6").Value                      'margen anual real
                wsTendencia.Cells(cont_cliente + 4, "O") = wsGrafCliente.Range("m6").Value                      'margen anual estandar real
                wsTendencia.Cells(cont_cliente + 5, "O") = wsGrafCliente.Range("k6").Value                      'facturacion anual mes
                
                
                'ELIMINAR #¡DIV/0! QUE SE GENERA DESDE ARCHIVO CLIENTE Y SE COPIA A TENDENCIA EN LOS PORCENTAJES
                If wsTendencia.Cells(cont_cliente, cont_mes).Value = 0 Then   'si facturacion total del mes es = 0 los porcentajes seran = a #¡DIV/0!
                    wsTendencia.Cells(cont_cliente + 1, cont_mes) = ""        '% utilidad estandar mes
                    wsTendencia.Cells(cont_cliente + 2, cont_mes) = ""        '% utilidad mes
                End If
                
                
            'contador Lista de clientes en tendencia,transferido,margen y margen.
                cont_cliente = cont_cliente + 6 'Cambiar cuando se agregen filas,para cambiar de un bloque de cliente a otro
                wbArchivo_Cliente.Close
        Loop
        
        wbArchivo_Tendencia.Save
        wsTendencia.Select
        Application.StatusBar = " Completado :)"
        MsgBox "¡Actualización de clientes completada correctamente!", vbOKOnly, "¡Terminado!"
        
        Exit Sub        'Detiene la ejecucion para que no haga las lineas de error
        
1:     MsgBox "No se completo la actualización, revise que el nombre del cliente en hoja 'reporte de clientes' sea igual al nombre del cliente en hoja 'actualizar datos' y que la direccion del archivo sea correcto.", vbOKOnly, "¡ERROR!"
       Application.StatusBar = (" ¡ERROR!")
       wbArchivo_Tendencia.Save
   

End Sub

    
