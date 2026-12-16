Attribute VB_Name = "General"
Public TbaGuardas As ListObject
Public TbaConfigGuarda As ListObject
Public TbaConfig As ListObject
Public Iniciaren As Integer
Public Finen As Integer
Public Nombre As String
Public InicioX As Double
Public InicioY As Double
Public Orientation As Boolean
Public Doblez As Double
Public Solapa As Double
Public Alas As Double
Public AltoBroche As Double
Public AnchoBroche As Double
Public Pendiente As Double
Public Ceja As Double
Public Ruta As String
Public Texto As String
Public Coordenadas(1 To 36, 1 To 2)
Public TbaTexto As ListObject
Public TxtPosicion As Integer
Public TxtFuente As String
Public TxtTamano As Integer
Public TxtRotacion As Integer

Sub General()
'La rutina general es la columna vertebral del programa, recopila los datos capturados en las tablas de configuracion, itera sobre el numero de guardas que seran dibujadas y para cada guarda calcula sus coordenadas
Dim i As Integer
Dim an As Double
Dim al As Double
Dim es As Double

Call Recopilar

Set TbaGuardas = Sheet3.ListObjects(1)
For i = Iniciaren To Finen
    Nombre = TbaGuardas.DataBodyRange.Cells(i, 1)
    Texto = TbaGuardas.DataBodyRange.Cells(i, 5)
    al = TbaGuardas.DataBodyRange.Cells(i, 2)
    an = TbaGuardas.DataBodyRange.Cells(i, 3)
    es = TbaGuardas.DataBodyRange.Cells(i, 4)
    Call CalcularCoordenadas(al, an, es)
    Call GenerarDXF
Next i
MsgBox "Finalizado"
End Sub

Sub Recopilar()

'Aqui se recopilan los datos de las tablas de configuracion en variables para luego hacer los calculos. No se vuelce a rquerir la hoja de excel , todo se calcula aqui. a excepcion de las medidas de las guardas, esas se leen en cada iteracion desde la tabla

Set TbaConfigGuarda = Sheet2.ListObjects(1)
Set TbaConfig = Sheet2.ListObjects(2)
Set TbaTexto = Sheet2.ListObjects(3)

'Recopilacion de la tabla general de la hoja 2
With TbaConfig.DataBodyRange
    Iniciaren = .Cells(1, 2)
    Finen = .Cells(2, 2)
    Ruta = .Cells(5, 2) + "\"
   
    
End With

'Recopilacion de la tabla de las guardas
With TbaConfigGuarda.DataBodyRange
    InicioX = .Cells(1, 2)
    InicioY = .Cells(2, 2)
    Orientation = .Cells(3, 2)
    Doblez = .Cells(4, 2)
    Solapa = .Cells(5, 2)
    Alas = .Cells(6, 2)
    AltoBroche = .Cells(7, 2)
    AnchoBroche = .Cells(8, 2)
    Pendiente = .Cells(9, 2)
    Ceja = .Cells(10, 2)
End With

'Recopilacion de las configuraciones de texto
With TbaTexto.DataBodyRange
    TxtFuente = .Cells(1, 2)
    TxtTamano = .Cells(2, 2)
    TxtPosicion = .Cells(3, 2)
    TxtRotacion = .Cells(4, 2)
End With


End Sub
Sub CalcularCoordenadas(Alto As Double, Ancho As Double, Grueso As Double)
'Coordenadas x
Coordenadas(1, 1) = InicioX
Coordenadas(2, 1) = InicioX + Ancho
Coordenadas(3, 1) = InicioX + Ancho + Grueso + Doblez
Coordenadas(4, 1) = InicioX + Ancho + Grueso + Doblez - Ceja
Coordenadas(5, 1) = InicioX + Ancho + Grueso + Doblez - Ceja
Coordenadas(6, 1) = InicioX + Ancho + Grueso + Doblez
Coordenadas(7, 1) = InicioX + Ancho + Grueso + Doblez + Pendiente
Coordenadas(8, 1) = InicioX + 2 * Ancho + Grueso + 2 * Doblez - Pendiente
Coordenadas(9, 1) = InicioX + 2 * Ancho + Grueso + 2 * Doblez
Coordenadas(10, 1) = InicioX + 2 * Ancho + Grueso + 2 * Doblez + Ceja
Coordenadas(11, 1) = InicioX + 2 * Ancho + Grueso + 2 * Doblez + Ceja
Coordenadas(12, 1) = InicioX + 2 * Ancho + Grueso + 2 * Doblez
Coordenadas(13, 1) = InicioX + 2 * Ancho + 2 * Grueso + 3 * Doblez
Coordenadas(14, 1) = InicioX + 2 * Ancho + 2 * Grueso + 4 * Doblez + Solapa
Coordenadas(15, 1) = InicioX + 2 * Ancho + 2 * Grueso + 4 * Doblez + Solapa
Coordenadas(16, 1) = InicioX + 2 * Ancho + 2 * Grueso + 4 * Doblez + Solapa + AnchoBroche
Coordenadas(17, 1) = InicioX + 2 * Ancho + 2 * Grueso + 4 * Doblez + Solapa + AnchoBroche
Coordenadas(18, 1) = InicioX + 2 * Ancho + 2 * Grueso + 4 * Doblez + Solapa
Coordenadas(19, 1) = InicioX + 2 * Ancho + 2 * Grueso + 4 * Doblez + Solapa
Coordenadas(20, 1) = InicioX + 2 * Ancho + 2 * Grueso + 4 * Doblez + Solapa + AnchoBroche
Coordenadas(21, 1) = InicioX + 2 * Ancho + 2 * Grueso + 4 * Doblez + Solapa + AnchoBroche
Coordenadas(22, 1) = InicioX + 2 * Ancho + 2 * Grueso + 4 * Doblez + Solapa
Coordenadas(23, 1) = InicioX + 2 * Ancho + 2 * Grueso + 4 * Doblez + Solapa
Coordenadas(24, 1) = InicioX + 2 * Ancho + 2 * Grueso + 3 * Doblez
Coordenadas(25, 1) = InicioX + 2 * Ancho + Grueso + 2 * Doblez
Coordenadas(26, 1) = InicioX + 2 * Ancho + Grueso + 2 * Doblez + Ceja
Coordenadas(27, 1) = InicioX + 2 * Ancho + Grueso + 2 * Doblez + Ceja
Coordenadas(28, 1) = InicioX + 2 * Ancho + Grueso + 2 * Doblez
Coordenadas(29, 1) = InicioX + 2 * Ancho + Grueso + 2 * Doblez - Pendiente
Coordenadas(30, 1) = InicioX + Ancho + Grueso + Doblez + Pendiente
Coordenadas(31, 1) = InicioX + Ancho + Grueso + Doblez
Coordenadas(32, 1) = InicioX + Ancho + Grueso + Doblez - Ceja
Coordenadas(33, 1) = InicioX + Ancho + Grueso + Doblez - Ceja
Coordenadas(34, 1) = InicioX + Ancho + Grueso + Doblez
Coordenadas(35, 1) = InicioX + Ancho
Coordenadas(36, 1) = InicioX


'CoordenadasY
'En las cejas se establece un valor predeterminado de pendiente de 3mm, podria fallar si el grueso del livro  es menor a6 mm
Dim espaciador As Double

espaciador = (Alto - 2 * AltoBroche) / 4
Coordenadas(1, 2) = InicioY + Alas + Grueso + Doblez
Coordenadas(2, 2) = InicioY + Alas + Grueso + Doblez
Coordenadas(3, 2) = InicioY + Alas + Grueso + Doblez
Coordenadas(4, 2) = InicioY + Alas + Grueso + Doblez - 3
Coordenadas(5, 2) = InicioY + Alas + Doblez + 3
Coordenadas(6, 2) = InicioY + Alas
Coordenadas(7, 2) = InicioY
Coordenadas(8, 2) = InicioY
Coordenadas(9, 2) = InicioY + Alas
Coordenadas(10, 2) = InicioY + Alas + Doblez + 3
Coordenadas(11, 2) = InicioY + Alas + Grueso + Doblez - 3
Coordenadas(12, 2) = InicioY + Alas + Grueso + Doblez
Coordenadas(13, 2) = InicioY + Alas + Grueso + Doblez
Coordenadas(14, 2) = InicioY + Alas + Grueso + Doblez
Coordenadas(15, 2) = InicioY + Alas + Grueso + Doblez + espaciador
Coordenadas(16, 2) = InicioY + Alas + Grueso + Doblez + espaciador
Coordenadas(17, 2) = InicioY + Alas + Grueso + Doblez + espaciador + AltoBroche
Coordenadas(18, 2) = InicioY + Alas + Grueso + Doblez + espaciador + AltoBroche
Coordenadas(19, 2) = InicioY + Alas + Grueso + 2 * Doblez + Alto - espaciador - AltoBroche
Coordenadas(20, 2) = InicioY + Alas + Grueso + 2 * Doblez + Alto - espaciador - AltoBroche
Coordenadas(21, 2) = InicioY + Alas + Grueso + 2 * Doblez + Alto - espaciador
Coordenadas(22, 2) = InicioY + Alas + Grueso + 2 * Doblez + Alto - espaciador
Coordenadas(23, 2) = InicioY + Alas + Grueso + 2 * Doblez + Alto
Coordenadas(24, 2) = InicioY + Alas + Grueso + 2 * Doblez + Alto
Coordenadas(25, 2) = InicioY + Alas + Grueso + 2 * Doblez + Alto
Coordenadas(26, 2) = InicioY + Alas + Grueso + 3 * Doblez + Alto + 3
Coordenadas(27, 2) = InicioY + Alas + 2 * Grueso + 3 * Doblez + Alto - 3
Coordenadas(28, 2) = InicioY + Alas + 2 * Grueso + 3 * Doblez + Alto
Coordenadas(29, 2) = InicioY + 2 * Alas + 2 * Grueso + 4 * Doblez + Alto
Coordenadas(30, 2) = InicioY + 2 * Alas + 2 * Grueso + 4 * Doblez + Alto
Coordenadas(31, 2) = InicioY + Alas + 2 * Grueso + 3 * Doblez + Alto
Coordenadas(32, 2) = InicioY + Alas + 2 * Grueso + 3 * Doblez + Alto - 3
Coordenadas(33, 2) = InicioY + Alas + Grueso + 3 * Doblez + Alto + 3
Coordenadas(34, 2) = InicioY + Alas + Grueso + 2 * Doblez + Alto
Coordenadas(35, 2) = InicioY + Alas + Grueso + 2 * Doblez + Alto
Coordenadas(36, 2) = InicioY + Alas + Grueso + 2 * Doblez + Alto

End Sub

Sub GenerarDXF()

    Dim f As Integer
    Dim Archivo As String
    
    Archivo = Ruta & Nombre & ".dxf"
    f = FreeFile
    
    Open Archivo For Output As #f
    
    ' ============================
    '   SECCIÓN HEADER (UNIDADES)
    ' ============================
    Print #f, "0"
    Print #f, "SECTION"
    Print #f, "2"
    Print #f, "HEADER"

    ' Establecer unidades en MILÍMETROS
    Print #f, "9"
    Print #f, "$INSUNITS"
    Print #f, "70"
    Print #f, "4"        ' 4 = milímetros

    Print #f, "0"
    Print #f, "ENDSEC"


   ' ============================
    '   TABLA DE ESTILOS (TABLES)
    ' ============================
    Print #f, "0"
    Print #f, "SECTION"
    Print #f, "2"
    Print #f, "TABLES"

    ' ===== Tabla STYLE =====
    Print #f, "0"
    Print #f, "TABLE"
    Print #f, "2"
    Print #f, "STYLE"
    Print #f, "70"
    Print #f, "1"        ' número de estilos

    ' Estilo definido por el usuario
    Print #f, "0"
    Print #f, "STYLE"
    Print #f, "2"
    Print #f, TxtFuente          ' nombre del estilo
    Print #f, "70"
    Print #f, "0"
    Print #f, "40"
    Print #f, "0"
    Print #f, "3"
    Print #f, LCase(TxtFuente) & ".shx"   ' archivo SHX
    Print #f, "4"
    Print #f, ""

    ' Cierre tabla STYLE
    Print #f, "0"
    Print #f, "ENDTAB"

    ' ===== Cierre de TABLES =====
    Print #f, "0"
    Print #f, "ENDSEC"


    ' ============================
    '   SECCIÓN ENTITIES
    ' ============================
    Print #f, "0"
    Print #f, "SECTION"
    Print #f, "2"
    Print #f, "ENTITIES"
    
    ' Llamamos a cada módulo PASANDO f
    Call CalcularCortes(f)
    If TbaConfig.DataBodyRange.Cells(4, 2) = 1 Then Call CalcularDoblez(f)
    If TbaConfig.DataBodyRange.Cells(3, 2) = 1 Then Call EscribirTexto(f)

    ' ============================
    '   CIERRE DEL DXF
    ' ============================
    Print #f, "0"
    Print #f, "ENDSEC"
    Print #f, "0"
    Print #f, "EOF"
    
    Close #f

End Sub

Sub CalcularCortes(ByVal f As Integer)
    Dim i As Long
    
    For i = 1 To 35
        EscribirLineaDXF f, _
            Coordenadas(i, 1), Coordenadas(i, 2), _
            Coordenadas(i + 1, 1), Coordenadas(i + 1, 2), _
            "Corte"
    Next i
    
    ' Cerrar la figura
    EscribirLineaDXF f, _
        Coordenadas(36, 1), Coordenadas(36, 2), _
        Coordenadas(1, 1), Coordenadas(1, 2), _
        "Corte"
End Sub
Sub CalcularDoblez(ByVal f As Integer)

'Punto 2
            EscribirLineaDXF f, _
            Coordenadas(2, 1), Coordenadas(2, 2), _
            Coordenadas(2, 1), Coordenadas(2, 2) + 10, _
            "Doblez"
'Punto 3a
            EscribirLineaDXF f, _
            Coordenadas(3, 1), Coordenadas(3, 2), _
            Coordenadas(3, 1), Coordenadas(3, 2) + 10, _
            "Doblez"
'Punto 3b
            EscribirLineaDXF f, _
            Coordenadas(3, 1), Coordenadas(3, 2), _
            Coordenadas(3, 1) + 10, Coordenadas(3, 2), _
            "Doblez"
'Punto 6
            EscribirLineaDXF f, _
            Coordenadas(6, 1), Coordenadas(6, 2), _
            Coordenadas(6, 1) + 10, Coordenadas(6, 2), _
            "Doblez"
'Punto 12a
            EscribirLineaDXF f, _
            Coordenadas(12, 1), Coordenadas(12, 2), _
            Coordenadas(12, 1), Coordenadas(12, 2) + 10, _
            "Doblez"
'Punto 12b
            EscribirLineaDXF f, _
            Coordenadas(12, 1), Coordenadas(12, 2), _
            Coordenadas(12, 1) - 10, Coordenadas(12, 2), _
            "Doblez"

'Punto 9
            EscribirLineaDXF f, _
            Coordenadas(9, 1), Coordenadas(9, 2), _
            Coordenadas(9, 1) - 10, Coordenadas(9, 2), _
            "Doblez"
'Punto 13
            EscribirLineaDXF f, _
            Coordenadas(13, 1), Coordenadas(13, 2), _
            Coordenadas(13, 1), Coordenadas(13, 2) + 10, _
            "Doblez"
'Punto 24
            EscribirLineaDXF f, _
            Coordenadas(24, 1), Coordenadas(24, 2), _
            Coordenadas(24, 1), Coordenadas(24, 2) - 10, _
            "Doblez"
'Punto 25a
            EscribirLineaDXF f, _
            Coordenadas(25, 1), Coordenadas(25, 2), _
            Coordenadas(25, 1) - 10, Coordenadas(25, 2), _
            "Doblez"
'Punto 25b
            EscribirLineaDXF f, _
            Coordenadas(25, 1), Coordenadas(25, 2), _
            Coordenadas(25, 1), Coordenadas(25, 2) - 10, _
            "Doblez"
'Punto 28
            EscribirLineaDXF f, _
            Coordenadas(28, 1), Coordenadas(28, 2), _
            Coordenadas(28, 1) - 10, Coordenadas(28, 2), _
            "Doblez"
'Punto 31
            EscribirLineaDXF f, _
            Coordenadas(31, 1), Coordenadas(31, 2), _
            Coordenadas(31, 1) + 10, Coordenadas(31, 2), _
            "Doblez"
'Punto 34a
            EscribirLineaDXF f, _
            Coordenadas(34, 1), Coordenadas(34, 2), _
            Coordenadas(34, 1) + 10, Coordenadas(34, 2), _
            "Doblez"
'Punto 34b
            EscribirLineaDXF f, _
            Coordenadas(34, 1), Coordenadas(34, 2), _
            Coordenadas(34, 1), Coordenadas(34, 2) - 10, _
            "Doblez"
'Punto 35
            EscribirLineaDXF f, _
            Coordenadas(35, 1), Coordenadas(35, 2), _
            Coordenadas(35, 1), Coordenadas(35, 2) - 10, _
            "Doblez"
End Sub

Sub EscribirLineaDXF( _
    ByVal f As Integer, _
    ByVal x1 As Double, ByVal y1 As Double, _
    ByVal x2 As Double, ByVal y2 As Double, _
    ByVal capa As String)

    Print #f, "0"
    Print #f, "LINE"
    Print #f, "8"
    Print #f, capa
    Print #f, "10"
    Print #f, x1
    Print #f, "20"
    Print #f, y1
    Print #f, "11"
    Print #f, x2
    Print #f, "21"
    Print #f, y2

End Sub
Sub EscribirTexto(ByVal f As Integer)
    Dim x As Double
    Dim y As Double

    ' ============================
    '   SELECCIÓN DE POSICIÓN
    ' ============================
    If TxtPosicion = 1 Then
        x = (Coordenadas(12, 1) + Coordenadas(13, 1)) / 2
        y = Coordenadas(12, 2) + 40

    ElseIf TxtPosicion = 2 Then
        x = (Coordenadas(23, 1) + Coordenadas(24, 1)) / 2
        y = Coordenadas(22, 2)

    End If

    ' ============================
    '   ENTIDAD MTEXT DXF
    ' ============================
    Print #f, "0"
    Print #f, "MTEXT"

    Print #f, "100"
    Print #f, "AcDbEntity"

    Print #f, "8"
    Print #f, "Texto"

    Print #f, "100"
    Print #f, "AcDbMText"

    ' Punto de inserción
    Print #f, "10"
    Print #f, x
    Print #f, "20"
    Print #f, y
    Print #f, "30"
    Print #f, 0

    ' Altura
    Print #f, "40"
    Print #f, TxtTamano

    ' Ancho del cuadro (grande para que no corte)
    Print #f, "41"
    Print #f, 500

    ' Rotación
    Print #f, "50"
    Print #f, TxtRotacion

    ' Alineación Middle Center
    Print #f, "71"
    Print #f, 5

    ' Contenido
    Print #f, "1"
    Print #f, Texto

End Sub



