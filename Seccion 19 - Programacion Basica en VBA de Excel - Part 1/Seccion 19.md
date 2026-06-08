###### **246. Meta del día**

**2da regla dorada programación:** Piensa durante el proceso











###### **247. Descarga Todo Código Sección**



alt + f11 -> intertar -> modulo

creamos todos los modulos con sus respectivas macros:

1. **Mod\_CopiarYPegar**
2. **Mod\_Looping**
3. **Mod\_Texto**
4. **Mod01\_loBasico**

\-----

Ir a la hoja de **Cero ->** insertar un botón -> asignar marcro -> **click en** pruebasBasicas

A lo largo de toda esta sección vamos a ir trabajando con la macro de **pruebasBasicas**









###### **248. Configurando el Panel de VBA**

**herramientas -> opciones**

1. Cambiar tamaño de fuente







###### **249. Protege tu Código de VBA**

**Herramientas -> Propiedades de VBAProject...**

1. Click en protección

contraseña: xlgricky20131415@@





















###### **250. Objetos, Métodos y Propiedades en VBA**



**Estructura de Sintaxis (Ejemplos)**

**1. Acción con Parámetros**

En este ejemplo se muestra cómo se ejecuta una acción (método) sobre un objeto definiendo una forma específica.



* **OBJETO: Naranja**
* **MÉTODO: .Comer**
* **PARÁMETRO: FormaDeComer**
* **VALOR: :=PelarYMorder**



**Código completo:**

Naranja.Comer FormaDeComer:=PelarYMorder





**-----**

**2. Definición de Atributos**

En este ejemplo se muestra cómo cambiar una característica (propiedad) de un objeto.

* **OBJETO: Naranja**
* **PROPIEDAD: .Color**
* **VALOR: =Anaranjado**



**Código completo:**

Naranja.Color = Anaranjado



**Diferencia clave:**

* **Método:** Es una **accion** (hacer algo). Suele usar **:=** para asignar valores a sus parámetros
* **Propiedad:** Es una **característica** (ser algo). Usar el **=** simple para asignar un nuevo valor.



\----

Las celdas son objetos.
La notación "." me permite elegir un método o propiedad.
1. **Métodos:** El icono verde son los métodos

2\. **Propiedades:** La mano señalando son propiedades (las propiedades también tienen sub propiedades)































###### **251. Jerarquías en VBA**



**Jerarquía de Objetos en Excel**

1. **EXCEL (**Nivel superior/Aplicación)
2. **LIBROS (WORKBOOKS)**
3. **HOJAS (SHEETS)**
4. **CELDAS (CELLS)**



|**Libro.Hoja.Celda<br />1. Workbooks("Libro1.xlsx").Sheets("Hoja2").Range("A5")<br /><br />**Esto es para especificarle a excel una ubicación en espacial|
|-|





































###### **252. El Objeto RANGE (Rango) en VBA**



**'El objeto "Range" (Rango)**



**'Selecciona la celda nombrada entre comillas**

Range("A5").Select



**'Selecciona un rango simple de celdas mencionadas entre comillas**

Range("A5:A14").Select



**'Selecciona celdas individuales no contiguas mencionadas entre comillas**

Range("A5,B7,C9").Select



**'Selecciona un rango formado por subrangos de celdas no contiguas nombradas entre comillas**

Range("A5:B5,A7:C7,A9:C10").Select































###### **253. El Objeto CELLS (Celdas) en VBA**



**'El Objeto "Cells" (Celda)**



**'Selecciona la celda donde coincide la FILA 1 y la COLUMNA 1 (A1)**

Cells(1, 1).Select



**'Selecciona la celda donde coincide la FILA 5 y la COLUMNA 1 (A5)**

Cells(5, 1).Select



**'Selecciona A1:A14 usando el objeto Cells (Celdas)**

Range(Cells(5, 1), Cells(14, 1)).Select









|**Diferencia entre El Objeto RANGE y CELLS<br />**La diferencia es la **forma en que te comunicas con Excel** para localizar una celda.<br />Mientras que **Range** es mas natural para los humanos, **Cells** es mucho mas potente para la lógica de programación.<br />Diferencias:<br /><br />**1.La Sintaxis (Como se escriben):<br />- Range("A1"):** Utiliza una **cadena de texto** (String). Es la misma nomenclatura que usas en las formulas de Excel. Es fácil de leer porque ves la letra de la columna.<br /><br />-**Cells(1,1):** Utiliza **indices numéricos** (Fila, Columna). Para excel, la columna "A" es la 1, la "B" es la 2, y asi sucesivamente.<br /><br /><br />**2. Rangos vs. Celdas Únicas:<br />- Range:** Puede referenciar una sola celda, pero su fuerte es seleccionar bloques completos (ej. "A1:B10") o celdas salteadas.<br /><br />**- Cells:** Por si solo, **solo puede referenciar una celda a la vez.** Para hacer un rango con **Cells,** tienes uqe meterlo dentro de un **Range,** como pusiste en tu ejemplo:<br />**Range(Cells(1,1), Cells(5,5)).<br /><br /><br />3. Uso de Variables (El punto mas importante):<br />**Aquí es donde **Cells** le gana a **Range** en programación:<br />**-Con Cells,** puedes usar un bucle (loop) para recorrer filas o columnas fácilmente usando números:<br /><br />For i = 1 To 10<br />    Cells(i, 1).Value = "Hola" 'Escribe en A1, A2, A3... hasta A10<br />Next i<br /><br />- Con **Range,** tendrías que concatenar texto para lograr lo mismo **(Range("A" \& i),** lo cual es mas lento y propenso a errores.|
|-|



|**Característica**|**Range**|**Cells**|
|-|-|-|
|**Referencia**|Letra y Numero ("A1")|Numero y numero (1, 1)|
|**Lectura**|Muy fácil de entender|Un poco abstracto|
|**Flexibilidad**|Ideal para rangos fijos y bloques|Ideal para bucles y cálculos matemáticos|
|**Capacidad**|Celdas únicas, rangos y seleccionas multiples|Solo una celda por instrucción|











































###### **254. El Objeto ACTIVECELL (Celda Activa) en VBA**



**'Pone en negrita la fuente de la celda activa**

ActiveCell.Font.Bold = True



Esa línea de código se traduce como: **"A la celda que está seleccionada ahora mismo, cámbiale el formato de letra a negrita".**



**Aquí el desglose rápido:**



* **ActiveCell:** El objeto (la celda donde tienes el cursor).
* **.Font:** La propiedad que controla la fuente (tipo de letra, color, tamaño).
* **.Bold:** La característica específica de negrita.
* **= True:** El valor que activa esa característica (Verdadero).



En resumen: es el equivalente en código a presionar el botón N (Negrita) de la barra de herramientas, pero aplicado únicamente a la celda que tengas activa en ese instante.







































###### **255. La Propiedad OFFSET (Desplazamiento) en VBA**



**'Selecciona el desplazamiento de una celda desde una celda específica**

**'se escribe OFFSET (FILA, COLUMNA)...**

**'Los números negativos desplazan hacia ARRIBA (FILA), o IZQUIERDA (COLUMNA)**



Range("A5").Offset(1, 0).Select

'También aplica a la celda activa

ActiveCell.Offset(0, 1).Select



**Aca:** Range("A5").Offset(1, 0).Select **tenemos**

1. **Objeto:** Range("A5")

**2. Propiedad:** Offset(1, 0)

3\. **Método:** Select 





|**La lógica del movimiento<br />Offset** no selecciona la celda que escribes, sino que la usa como **punto de partida** para saltar a otra.<br /><br />- **Range("A5").Offset(1, 0).Select<br />**   - **Punto de partida:** A5.<br />   - **Movimiento:** 1 fila hacia abajo, 0 columnas hacia el lado.<br />   - **Resultado:** Selecciona A6.<br /><br />- **ActiveCell.Offset(0, 1).Select<br />   - Punto de partida:** Donde sea que estés parado.<br />   - **Movimiento:** 0 filas, 1 columna a la derecha.<br />   - **Resultado:** Selecciona la celda que está justo a la derecha de la activa.|
|-|





**Guía rápida de coordenadas**
Imagina que **Offset(Fila, Columna)** es un plano cartesiano:



|**Dirección**|**Coordenada**|**Ejmplo**|
|-|-|-|
|**Abajo**|Fila positiva|.Offset(1, 0)|
|**Arriba**|Fila negativa|.Offset(-1,0)|
|**Derecha**|Columna positiva|.Offset(0,1)|
|**Izquierda**|Columna negativa|.Offset(0,-1)|







































###### **256. La Propiedad END (fin) en VBA**





**'MOVERSE A LA DERECHA**

**'Moverse hasta el final del rango**

Range("A5").Select

Selection.End(xlToRight).Select



**'Lo mismo pero estableciendo la celda inicial en la misma línea de código**

Range("A5").End(xlToRight).Select

**'Lo mismo pero invocando la celda activa**

ActiveCell.End(xlToRight).Select



**'MOVERSE A LA IZQUIERDA**

**'Moverse hasta el comienzo del rango**

Range("D5").Select

Selection.End(xlToLeft).Select



**'Lo mismo pero estableciendo la celda inicial en la misma línea de código**

Range("D5").End(xlToLeft).Select

**'Lo mismo pero invocando la celda activa**

ActiveCell.End(xlToLeft).Select



**'MOVERSE HACIA ARRIBA**

**'Moverse hasta la parte superior del rango**

Range("D5").Select

Selection.End(xlUp).Select





|Range("A5").Select<br />Selection.End(xlToRight).Select<br /><br />Yo lo puedo simplificar, lo puedo escribir así:<br />Range("A5").End(xlToRight).Select (**forma sintética)<br />**|
|-|



















































###### **257. La Propiedad RANGE (Rango) en VBA**



**'Seleccionando hacia la DERECHA**

**'Seleccionar desde una celda específica (A5), hasta...**

**'...la de más a la DERECHA del rango**



Range("A5").Select

Range(Selection, Selection.End(xlToRight)).Select



**'Lo mismo, pero usando "Range("A5")" COMO la selección**

Range(Range("A5"), Range("A5").End(xlToRight)).Select



**'Lo mismo, pero usando LA CELDA ACTIVA como la selección**

**'...ActiveCell es cualquier celda que actualmente está seleccionada**



Range(ActiveCell, ActiveCell.End(xlToRight)).Select



**'Seleccionando hacia la IZQUERDA**

**'Seleccionar desde una celda específica (A5), hasta...**

**'...la de más a la IZQUIERDA del rango**



Range("D5").Select

Range(Selection, Selection.End(xlToLeft)).Select



**'Lo mismo, pero usando "Range("A5")" COMO la selección**

Range(Range("D5"), Range("D5").End(xlToLeft)).Select



**'Lo mismo, pero usando LA CELDA ACTIVA como la selección**

**'...ActiveCell es cualquier celda que actualmente está seleccionada**



Range(ActiveCell, ActiveCell.End(xlToLeft)).Select





























###### **258. La Propiedad CURRENTREGION (Region Actual)**



**'La propiedad CURRENT REGION (Región Actual)**



**'Selecciona el rango actual alrededor de la selda elegida**

Range("A5").CurrentRegion.Select



**'Hace lo mismo utilizando CELLS**

Cells(5, 1).CurrentRegion.Select



**'Hace lo mismo basado en la celda actualmente activa**

ActiveCell.CurrentRegion.Select







































###### **259. La Diferencia Entre los Métodos SELECT y ACTIVATE en VBA**



**'Método SELECT Vs. método ACTIVATE**

**'A veces ambos métodos hacen lo mismo**

**'Haz una selección desde A5 hasta A14  luego ejecuta este código**



Range("A9").Select



**'Haz una selección desde A5 hasta A14  luego ejecuta este código**

Range("A9").Activate



**'A9 se transforma en la celda activa, sin salir de la selección del rango**



|Range("A5:A14").Select<br />Range("A9").Activate|
|-|













































###### **260. Navegar entre Hojas en VBA**



**'Las propiedades NEXT (siguiente) y PREVIOUS (anterior)**



**'Moverse entre hojas**

**'Moverse desde la hoja activa hasta la siguiente a la DERECHA**

ActiveSheet.Next.Select

**'Moverse desde la hoja activa hasta la siguiente a la IZQUIERDA**

ActiveSheet.Previous.Select



**'Seleccionar una hoja usando su nombre**

Sheets("Hoja2").Select (pero hay un problema. si nosotros cambiamos de nombre "Hoja2" a "Hoja3". nos sale un error)

















###### **261. Usar El Nombre VB de cada Hoja en VBA**





**'Seleccionar una hoja usando su nombre**

Sheets("Hoja2").Select



**'Seleccionar una hoja usando el nombre VB CODE (Definido en la ventana de “propiedades”)**

Hoja2.Select

Puedes cambiar las propiedades de las hojas en Visual Basic

























###### **262. Diferencia entre SHEETS y WORKSHEETS en VBA**



**'Objeto SHEETS Vs. objeto WORKSHEETS**

**'Una WORKSheet es la hoja regular de EXCEL**

**'Una SHEET es CUALQUIER tipo de hoja**

**'Ve a Excel, presiona F11 para agregar un gráfico, y luego ejecuta este código**



**'Esto funciona porque "Sheets" reconoce a todos los elementos “hoja”**

Sheets("Sales Data").Select

**'Esto funciona porque "Sheets" reconoce a todos los elementos “hoja”**

Sheets("Gráfico1").Select

**'Esto funciona porque "Sales Data" es una hoja regular de Excel**

Worksheets("Sales Data").Select

**'Esto NO funciona porque "Gráfico1" NO es una hoja regular de Excel**

Worksheets("Gráfico1").Select



**----------**

**Sheets =** Cualquier tipo de hoja

**Worksheets =** Solo hojas de calculo





































###### **263. Navegar entre Libros en VBA**

Hemos aprendido todo lo que tiene que ver con programcion en celdas y en hojas.

Lo que sigue en jerarquía es trabajar con la programación para libros o workbooks





**'\*\*\*\*\*\*\*\*\*\*\*\* LIBROS\*\*\*\*\*\*\*\*\*\*\*\***



**'Activar el libro actual (donde reside el código)**

ThisWorkbook.Activate



**'Activar el libro mencionado (no reconoce mayúsculas, se puede omitir la extensión)**

Workbooks("Mi-Libro-de-Macros").Activate

**'Activa el libro en la posición de índice 1**

**'Observa que el índice número 1 es el orden en que abriste los libros**

Workbooks(1).Activate



**'NOTA: debes ACTIVAR un libro diferente, antes de poder seleccionar sus hojas**

**'Esto funcionará bien...**

**'Activa el libro mencionado (no reconoce mayúsculas)**

Workbooks("Libro1").Activate     'Activa el otro libro...

Sheets("Hoja2").Select         'LUEGO selecciona la hoja (NOTA: NO necesitas especificar

&#x20;                                   **'el nombre del libro otra vez ya que ahora es el libro ACTIVO)**

**'Esto NO funcionará...**

Workbooks("Libro1").Sheets("Hoja2").Select





































###### **264. La Propiedad VALUE: Escribiendo Datos en VBA**





**'\*\*\*\*\*\*\*\*\*\*\*\* ESCRIBIR EN LAS CELDAS \*\*\*\*\*\*\*\*\*\*\*\***



**'La propiedad VALUE (Valor)**



**'Escribir en una celda usando su ubicación**

Range("A1").Value = "Hola Mundo"



**'Escribir en un rango usando su ubicación**

Range("B2:G11").Value = "Hola Mundo 2"



**'Escribir en una celda usando CELLS**

Cells(13, 1).Value = "Esto es A13"



**'Ingresar un número (NOTA: no se necesitan las comillas)**

Range("A1").Value = 1234



**'Escribir en una celda usando la nombre código VB de la hoja y la ubicación de la celda**

DV.Range("A1").Value = "¡Hice esto desde la hoja 1!"



**'Escribir en una celda de otro libro (observa la jerarquía)**

**W**orkbooks("Libro1.xlsx"). \_

&#x20;   Sheets("Hoja1"). \_

&#x20;       Range("A1").Value = "¡Hice esto desde otro Libro!"



**'Escribir el valor de una variable en una celda**

**'Aquí defines la variable**

MiPrimeraVariable = "Es un lindo día :)"

**'Escribe ese valor en la celda A1**

Range("A1").Value = MiPrimeraVariable



































###### **265. La Propiedad VALUE: Leyendo y Escribiendo Datos en VBA**



**'\*\*\*\*\*\*\*\*\*\*\*\* LEER Y ESCRIBIR VALORES EN LAS CELDAS \*\*\*\*\*\*\*\*\*\*\*\***



**'Escribir el valor de una celda en otra celda**

Range("B1").Value = Range("A1").Value



**'Escribir el valor de un rango en otro rango**

Range("B1:B5").Value = Range("A1:A5").Value



**'Escribir el valor de una variable en una celda**

**'La variable contendrá el valor de la celda activa**

MiSegundaVariable = ActiveCell.Value

**'Escribe ese valor en la celda G18**

Range("G18").Value = MiSegundaVariable



















###### **266. Copiar y Pegar en VBA: Mod\_CopiarYPegar**





**Private Sub CopiandoYPegando()**



**'\*\*\*\*\*\*\*\*\*\*\*\* COPIAR Y PEGAR SIMPLE \*\*\*\*\*\*\*\*\*\*\*\***



**'Copiar y pegar simple en la misma hoja**



**'Rango origen	Rango Destino**

Range("A1").Copy Range("B1")

**'Rango origen	Rango Destino**

Range("A1:A3").Copy Range("B1:B3")

**'Método alternativo**

Range("A1:A3").Copy Range("B1")





\----

**VALUE:** Solo copia el valor que esta contenido
**COPY:** copia el valor y formato





**----**

**'Copiar y pegar simple en otra hoja (del mismo libro)**



**'Hoja origen 	rango origen           hoja destino	rango destino**

Worksheets("Hoja1").Range("A1").Copy Worksheets("Hoja2").Range("A1")



**'Copiar y pegar simple en otra hoja (de otro libro)**



**'Especificar el nombre del libro, de la hoja, y el rango, tanto del origen como del destino**

Workbooks("Libro1.xlsx").Worksheets("Hoja1").Range("A1").Copy \_

&#x20;       Workbooks("Mi-Libro-de-Macros.xlsm").Worksheets("Hoja2").Range("B1")

&#x20;       

**'Como antes pero usando la propiedad "Current Region" (región actual)**

Workbooks("Libro1.xlsx").Worksheets("Hoja1").Range("A1").CurrentRegion.Copy \_

&#x20;       Workbooks("Mi-Libro-de-Macros.xlsm").Worksheets("Hoja2").Range("B1")











**'\*\*\*\*\*\*\*\*\*\*\*\* COPIAR Y PEGAR ESPECIAL \*\*\*\*\*\*\*\*\*\*\*\***



**'NOTE: copiar y pegar individual NO produce los guiones que giran alrededor de la selección,** 

**'Pero copiar y pegar lineas separada SÍ los produce. Eliminalos con esto:**

Application.CutCopyMode = False





**'Copiar y pegar el FORMATO con PasteSpecial (Pegado especial)**

**'Origen**

Range("A1").Copy

**'Destino**

Range("B1").PasteSpecial xlPasteFormats

**'Eliminar guiones giratorios**

Application.CutCopyMode = False





**'Copiar y pegar el VALOR con PasteSpecial (Pegado especial)**

**'Origen**

Range("A1").Copy

**'Destino**

Range("B1").PasteSpecial xlPasteValues

**'Eliminar guiones giratorios**

Application.CutCopyMode = False







End Sub







































###### **267. Otras Propiedades Frecuentes en VBA**



**'\*\*\*\*\*\*\*\*\*\*\*\* PROPIEDADES UTILIZADAS FRECUENTEMENTE \*\*\*\*\*\*\*\*\*\*\*\***



**'La propiedad FONT (Fuente)**



**'Establecer la fuente de A1 como negrita**

Range("A1").Font.Bold = True

Range("A1").Font.Bold = False



**'Establecer la fuente de A1 como negrita**

Range("A1").Font.FontStyle = "Bold"

**'Establecer la fuente de A1 como regular**

Range("A1").Font.FontStyle = "Regular"

**'Establecer más de un atributo usando FontStyle**

Range("A1").Font.FontStyle = "Bold italic"





**'La propiedad INTERIOR**

Range("A1").Interior.Color = vbRed















































###### **268. Actividad Practica #2 - Programar un Arcoíris**



Esta en **Programar^Mun^MArcoiris^M(Con Codigo).xlsx**

























