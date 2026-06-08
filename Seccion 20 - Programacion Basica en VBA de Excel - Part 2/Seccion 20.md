###### **270. Meta del Dia 20**

**Regla 3: Prueba. Luego prueba y luego... vuelve a probar**











###### **271. La Propiedad ADDESS (Ubicación) en VBA**

**'\*\*\*\*\*\*\*\*\*\*\*\*MÁS PROPIEDADES ÚTILES \*\*\*\*\*\*\*\*\*\*\*\***



**'La propiedad ADDRESS (Ubicación)**



**'Obtener la ubicación de la celda activa**

LaUbicaciónDeMiCelda = ActiveCell.Address



**'Obtener la ubicación de la última celda del rango DEBAJO de A5**

LaUbicaciónDeLaUltimaFila = Range("A5").End(xlDown).Address



**'Obtener la ubicación de la última celda en el rango a la DERECHA de A5**

LaUbicaciónDeLaUltimaColumna = Range("A5").End(xlToRight).Address



**'Obtener la ubicación de la última fila comenzando desde abajo y hacia arriba**

LaUbicaciónDeLaFilaFinal = Range("A1048576").End(xlUp).Address



**'Obtener la ubicación de la primera fila vacía DESPUÉS de la última fila**

LaPrimeraUbicacionVacia = Range("A1048576").End(xlUp).Offset(1, 0).Address





































###### **272. Las Propiedades ROW (Fila) y COLUMN (Columna) en VBA**





**'La Propiedad ROW (Fila)**



**'Obtener el número de fila de la celda activa**

NúmeroDeFila = ActiveCell.Row



**'Obtener el número de la última fila de un rango, moviendo hacia abajo desde A5**

MiUltimaFila = Range("A5").End(xlDown).Row







**'La propiedad COLUMN (Columna)**



**'Obtener el numero de columna de la celda activa**

NumeroDeColumna = ActiveCell.Column



**'Obtener el número de la última fila de un rango, moviendo hacia la derecha desde A5**

MiUltimaColumna = Range("A5").End(xlToRight).Column







































###### **273. Obtener la Letra de la Columna con SPLIT (Dividir) en VBA**



**'Obtener la LETRA de la columna de la celda activa**

LaLetraDeLaColumna = Split(ActiveCell.Address, "$")(1)



**'Obtener el número de fila de la celda activa (método alternativo)**

NumeroDeFila = Split(ActiveCell.Address, "$")(2)





|**Split** corta un texto en partes usando un **separador**, y devuelve un array. El **(1)** indica que quieres el **segundo elemento** (índice 1, porque VBA empieza en 0).<br /><br />**¿Por qué funciona así?<br />ActiveCell.Address** devuelve algo como "$B$5".<br />**Split("$B$5", "$")** lo corta por cada **$** y produce:<br />|
|-|

|**Indice**|**Valor**|
|-|-|
|(0)|"" (vacío, antes del primer $)|
|(1)|"B" ← la columna|
|(2)|"5" ← la fila|



Entonces (1) te da la **letra de la columna.**



**Ejemplo práctico:**

|Sub ObtenerColumna()<br />    Dim LaLetraDeLaColumna As String<br />    LaLetraDeLaColumna = Split(ActiveCell.Address, "$")(1)<br />    MsgBox "Columna: " \& LaLetraDeLaColumna<br />End Sub|
|-|



Si estás en celda **D10** → muestra: **"Columna: D"**



















































###### **274. Mas Propiedades Útiles en VBA**

**'\*\*\*\*\*\*\*\*\*\*\*\* AÚN MÁS PROPIEDADES ÚTILES \*\*\*\*\*\*\*\*\*\*\*\***



**'Obtener el nombre de usuario de Windows**

MiNombreDeUsuario = Environ$("UserName")



**'Obtener el nombre del libro activo (Nota: “activo” no necesariamente es ESTE libro)**

NombreDelLibroActivo = ActiveWorkbook.Name



**'Obtener el nombre de ESTE libro (No necesariamente el libro activo)**

NombreDeEsteLibro = ThisWorkbook.Name



**'Obtener la ruta del libro activo**

MiRuta = ActiveWorkbook.Path



**'Obtener la ruta de este libro**

MiRuta = ThisWorkbook.Path



**'Obtener la ruta del libro activo y adjuntar el nombre del libro**

NombreCompletoDelLibro = ActiveWorkbook.FullName



**'Obtener la ruta a este libro y adjuntar el nombre del libro**

NombreCompletoDelLibro = ThisWorkbook.FullName



**'Obtener el nombre de la hoja actual**

NombreDeLaHoja = ActiveSheet.Name



**'Obtener la ubicación de la celda activa**

MiCelda = ActiveCell.Address









































###### **275. Mas Propiedades Útiles en VBA... Aun**



**'Obtener distintas propiedades del libro activo**

**'Nombre de la aplicación**

DistintasPropiedades = ActiveWorkbook.BuiltinDocumentProperties("Application Name")



**'Autor**

DistintasPropiedades = ActiveWorkbook.BuiltinDocumentProperties("Author")



**'Compañía**

DistintasPropiedades = ActiveWorkbook.BuiltinDocumentProperties("Company")



**'Fecha de creación**

DistintasPropiedades = ActiveWorkbook.BuiltinDocumentProperties("Creation Date")



**'Último autor**

DistintasPropiedades = ActiveWorkbook.BuiltinDocumentProperties("Last Author")



**'Última fecha de grabación**

DistintasPropiedades = ActiveWorkbook.BuiltinDocumentProperties("Last Save Time")



**'Obtener el conteo del número total de hojas del libro**

MiCuenta = ActiveWorkbook.Sheets.Count      'o

MiCuenta = Sheets.Count                     '...si sabes que estás en el libro correcto



**'Obtener el índice de la hoja actual**

ElNumeroDeHoja = ActiveSheet.Index



**'Obtener el conteo del número de libros abiertos**

ConteoDeLibrosAbiertos = Application.Workbooks.Count



































###### **276. Abrir Libros Programáticamente en VBA**



**'Abriendo libros**



**'Abrir un libro**

Workbooks.Open Filename:="C:\\Users\\Fede\\Escritorio\\Libro1.xlsx"



**'Abrir un libro en modo solo lectura**

Workbooks.Open Filename:= \_

&#x20;   "C:\\Users\\Fede\\Escritorio\\Libro1.xlsx", ReadOnly:=True



**'Abrir un libro protegido con contraseña**

Workbooks.Open Filename:= \_

&#x20;   "C:\\Users\\Fede\\Escritorio\\LibroProtegido.xlsx", Password:="hola"

&#x20;

**'Parámetros adicionales cuando abres libros**

**'Separar con comas (se pueden combinar)**

**'**

**'UpdateLinks:=0         ‘NO actualiza ningúna referencia o link externo (por defecto)**

**'UpdateLinks:=3         ‘SI actualiza referencias externas o links**

**'**

**'Notify:=True           ‘Si está protegido, lo abre como solo lectura, y notifica cuando se libera**

**'Notify:=False          ‘Por defecto… no hace lo anterior**

**'**

**'AddtoMRU:=True         'Agrega el archivo abierto a la lista de "Usados Recientemente" 'AddtoMRU:=False        'No lo agrega**

































###### **277. Cerrar Libros Programáticamente en VBA**



**'Cierra el libro activo (preguntará si guardas los cambios) about changes)**

ActiveWorkbook.Close



**'Cierra los libros según índice (el orden en que fue abierto)**

Workbooks(1).Close



**'Cierra el libro activo (guardará los cambios)**

ActiveWorkbook.Close SaveChanges:=True



**'Cierra el libro activo (NO guardará los cambios)**

ActiveWorkbook.Close SaveChanges:=False





**End Sub**



















###### **278. ACTIVIDAD PRACTICA #3 - AbreEscribeCierra()**





|**Flujo — AbreEscribeCierra<br /><br />**```<br />1. Crear Libro1.xlsx (3 hojas) → guardarlo en la carpeta destino<br />         ↓<br />2. Abrir MacrosPrincipales.xlsm → Alt+F11 → Insertar Módulo<br />         ↓<br />3. Escribir Sub AbreEscribeCierra() con:<br />   ├── Workbooks.Open      → abre el archivo<br />   ├── Workbooks.Activate  → lo pone en foco<br />   ├── Worksheets.Activate → activa la hoja antes de Select (evita error 1004)<br />   ├── .Select + .Value    → selecciona celda y escribe (2 líneas)<br />   ├── .Value directo      → escribe sin Select (1 línea, Hoja2)<br />   ├── .Range("A1:B5")     → escribe en rango completo (1 línea, Hoja3)<br />   └── .Close SaveChanges:=True → cierra guardando<br />         ↓<br />4. Cerrar MacrosPrincipales.xlsm manualmente<br />         ↓<br />5. Ejecutar macro con F5 → verifica las 3 hojas con texto ✓<br />```<br /><br />**Lección clave aprendida:<br />**> La macro debe vivir en un archivo \*\*distinto\*\* al que va a manipular. Si está en el mismo libro que se cierra → error.|
|-|





**ANTES (fallaba):**

vbaSub AbreEscribeCierra()

&#x20;   Workbooks.Open Filename:= \_

&#x20;       "C:\\Users\\PRUEB\\OneDrive\\Documentos\\CursoExcelBasicoIntermedioAvanzado\\" \& \_

&#x20;       "Seccion 20 - Programacion Basica en VBA de Excel - Part 2\\MacrosPrincipales.xlsm"

&#x20;   Workbooks("MacrosPrincipales.xlsm").Activate

&#x20;   Worksheets("Hoja1").Range("A1").Select

&#x20;   Selection.Value = "Esta es la celda A1"

&#x20;   Worksheets("Hoja2").Range("A1").Value = "Esta también es la celda A1"

&#x20;   Worksheets("Hoja3").Range("A1:B5").Value = "Curso"

&#x20;   Workbooks("MacrosPrincipales.xlsm").Close SaveChanges:=True

End Sub



**AHORA (corregido):**

vbaSub AbreEscribeCierra()

&#x20;   Workbooks.Open Filename:= \_

&#x20;       "C:\\Users\\PRUEB\\OneDrive\\Documentos\\CursoExcelBasicoIntermedioAvanzado\\" \& \_

&#x20;       "Seccion 20 - Programacion Basica en VBA de Excel - Part 2\\MacrosPrincipales.xlsm"

&#x20;   Workbooks("MacrosPrincipales.xlsm").Activate

&#x20;   Worksheets("Hoja1").Activate

&#x20;   Worksheets("Hoja1").Range("A1").Select

&#x20;   Selection.Value = "Esta es la celda A1"

&#x20;   Worksheets("Hoja2").Range("A1").Value = "Esta también es la celda A1"

&#x20;   Worksheets("Hoja3").Range("A1:B5").Value = "Curso"

&#x20;   Workbooks("MacrosPrincipales.xlsm").Close SaveChanges:=True

End Sub

**Única diferencia:** se agregó **Worksheets("Hoja1").Activate** para que la hoja esté activa antes de ejecutar el **.Select.**

