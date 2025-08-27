    'Columnas donde se introducen valores
    Const COLUMN_CANTIDAD As Long = 5 'Columna E
    Const COLUMN_COMPROBANTE As Long = 9 'COlumna I
    Const COLUMN_NOMINA As Long = 10 'Columna J
    Const COLUMN_TICKET As Long = 11 'Columna K
    Const COLUMN_COMBUSTIBLE As Long = 12 'Columna L
    
    'Columnas que alojaran los resultados
    Const COLUMN_COMPROBADO As Long = 7 'Columna G
    Const COLUMN_DIFERENCIA As Long = 13 'Columna M
    
    'Variables a usar
    Dim Celda As Range ' Variable para iterar sobre las celdas en el rango
    Dim Comprobado As Double
    Dim Cantidad As Double
    Dim Ticket As Double
    Dim Combustible As Double
    Dim Diferencia As Double
    
    ' Desactivar eventos para evitar un bucle infinito
    Application.EnableEvents = False
    On Error GoTo ManejarError
    
    ' Iterar a través de cada celda en el rango modificado (Target)
    For Each Celda In Target
        
        ' Verificamos si la celda actual (Celda) está en una de las columnas de entrada
        If Not Intersect(Celda, Me.Range("E:F")) Is Nothing Or Not Intersect(Celda, Me.Range("I:I")) Is Nothing Or Not Intersect(Celda, Me.Range("K:L")) Is Nothing Then
            
            ' Evitamos que la macro se ejecute en las filas de encabezado (ajusta el 1 a tu fila de inicio de datos)
            If Celda.Row > 1 Then
                
                ' Obtenemos los valores de la fila actual
                Cantidad = Me.Cells(Celda.Row, COLUMN_CANTIDAD).Value
                Comprobado = Me.Cells(Celda.Row, COLUMN_COMPROBANTE).Value + Me.Cells(Celda.Row, COLUMN_TICKET).Value + Me.Cells(Celda.Row, COLUMN_COMBUSTIBLE).Value
                
                'Se calcula la diferencia
                Diferencia = Cantidad - Comprobado
                
                'Se guarda el gasto comprobado donde corresponde
                Me.Cells(Celda.Row, COLUMN_COMPROBADO).Value = Comprobado
                
                'Se guarda la diferencia donde corresponde
                Me.Cells(Celda.Row, COLUMN_DIFERENCIA).Value = Diferencia
                
                'Si la diferencia es positiva se guarda en la columna de Nomina de lo contrario se guardara un 0
                If Diferencia > 0 Then
                    Me.Cells(Celda.Row, COLUMN_NOMINA).Value = Diferencia
                Else
                    Me.Cells(Celda.Row, COLUMN_NOMINA).Value = 0
                End If
                
            End If
        End If
    Next Celda
    
ManejarError:
    ' Re-activar los eventos al final, incluso si hay un error
    Application.EnableEvents = True