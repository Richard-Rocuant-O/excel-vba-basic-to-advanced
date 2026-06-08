###### **302. Meta del Dia 22**

**Regla del programador n4:** Lleva un libro de macros



1. Variables **(ya lo vimos en 21)**
2. Loops **(ya lo vimos en 21)**
3. Pruebas Logicas **(ya lo vimos en 21)**
4. Calculos **(se toca en este curso)**
5. Cajas de texto **(se toca en este curso)**
6. Arrays **(se toca en este curso)**



**Regla n4:** Se explicito. VBA no adivina

























**--------------------------------------------------------------------------------------------------------------------------------FORMULAS--------------------------------------------------------------------------------------------------------------------------------**







###### **303. Formulas - Cálculos Simple Desde el Código en VBA: Mod\_70\_Calculos.txt**



|'Este módulo muestra varias maneras de realizar cálculos desde el código<br /><br />'Declaración de las variables<br />Dim MiUltimaFila As Integer        'Obtiene el número de la última fila para el loop For/Next<br /><br /><br />**Sub CalculosEnCodigo()<br />**'Realizar cálculos simples en el código<br /><br />'Declaración de las variables locales<br />Dim X As Integer        'Un contador simple para usar en los loops<br /><br />    'Selección de la hoja correta (nombre vb)<br />    ShCalculos.Select<br />    <br />    'Limpiar celdas ocupadas<br />    Range("G2:I1000000").ClearContents<br />      <br />    'Obtener el número de la última fila<br />    MiUltimaFila = Range("A100000").End(xlUp).Row<br />    <br />    'Repetir tantas veces como filas hay en la tabla<br />    For X = 2 To MiUltimaFila<br />        <br />        'Escribir el valos de la celda(X,4 (Columna D)) más 1 en la celda (X,7 (columna G))<br />        Cells(X, 7) = Cells(X, 4) + 1<br />    <br />    'Fin del loop<br />    Next<br /><br />**End Sub**|
|-|



**Resultado:** Suma 1 edad mas en la fila G (que el proximo año cumplirán 1 año mas)





















































###### **304. Formulas - Escribir Formulas en una Celda en VBA: Mod\_70\_Calculos.txt**





|**Sub EscribirFormulasEnCeldasSimples()<br /><br />**    'Macro grabada de la celda H2 con la fórmula (=65-G2)<br />    Range("H2").Select<br />    ActiveCell.FormulaR1C1 = "=65-RC\[-1]"<br />    <br />    'Usando .Formula - Funciona si la celda activa es la celda CORRECTA<br />    **ActiveCell.Formula = "=65-G2"<br />**    <br />    'Usando .FormulaR1C1...R2 es Fila(Row) 2, C7 es Columna 7<br />    '...esencialmente es una referencia absoluta (R1C1 = $A$1, and R2C7 = $G$2)<br />    **ActiveCell.FormulaR1C1 = "=65-R2C7"<br />**    <br />    'Usando .FormulaR1C1 otra vez, pero ahora RELATIVAMENTE<br />    'R no tiene número (nos quedamos en la misma fila), C\[-1] significa que buscamos en la columna de la izquierda<br />    'RC\[1] buscaría una columna a la derecha<br />    **ActiveCell.FormulaR1C1 = "=65-RC\[-1]"<br /><br />End Sub**|
|-|



La macro muestra **3 formas distintas de escribir la misma formula =65-G2** en VBA:

###### **Forma 1 - .Formula (la mas simple)**

|ActiveCell.Formula = "=65-G2"|
|-|



Escribe la formula en notación normal de Excel. Solo funciona si la celda activa **ya es H2** antes de ejecutar



###### **Forma 2- .FormulaR1C1 Absoluta**

|ActiveCell.FormulaR1C1 = "=65-R2C7"|
|-|

Usa el sistema R1C1 donde:

* **R2 =** Fila 2
* **C7 =** Columna 7 (que es G)



Es equivalente a escribir **=$G$2** - **Referencia absoluta,** siempre apunta a la misma celda sin importar donde estés.





###### **Forma 3- .FormulaR1C1 Relativa**

|ActiveCell.FormulaR1C1 = "=65-RC\[-1]"|
|-|

* **R** sin numero = **misma fila** donde estas
* **C\[-1] = una columna a la izquierda**



Es equivalente a **=65-62** cuando estas en H2. Si la copias a H3, automáticamente se convierte en **=65-G3.** Es una **referencia relativa.**



**Resumen visual:**

|**Forma**|**Código**|**Equivalente Excel**|
|-|-|-|
|.**Formula**|"=65-G2"|=65-G2|
|.**FormulaR1C1** absoluta|"=65-R2C7"|=65-$G$2|
|**.FormulaR1C1** relativa|"=65-RC\[-1]"|=65-G2 (se mueve con la celda)|



La más usada en macros grabadas es RC\[-1] porque se adapta cuando arrastras la fórmula hacia abajo.



**------------------------------------------------------------------------------------**

**Sistema normal (A1):**

* Las columnas se identifican con **letras ->** A, B, C...
* Ejemplo: **G2 =** columna G, fila 2



**Sistema R1C1:**

* Todo se identifica con **números**
* **R** = Row (fila), **C =** Column (Columna)
* Ejemplo: **R2C7 =** fila 2, columna 7 (que es lo mismo que **G2**)





**------------------------------------------------------------------------------------**

**¿Por que existe?**



Porque en VBA cuando grabas macros o trabajas con bucles, es mucho más fácil moverse con números que con letras:



|\*\*' Con A1 — difícil de iterar<br />**Range("G2").Formula = "=65-F2"<br /><br />**' Con R1C1 — fácil de iterar con variables<br />\*\*ActiveCell.FormulaR1C1 = "=65-RC\[-1]"  ' siempre 1 columna a la izquierda|
|-|



**Referencia absoluta vs relativa en R1C1**



|**Notacion**|**Significado**|
|-|-|
|**R2C7**|Fila 2, columna 7 - **absoluta** (fija)|
|**RC\[-1]**|Misma fila, 1 columna izquierda - **relativa** (se mueve)|
|**R\[1]C**|1 fila abajo, misma columna - **relativa**|



\*\*(\*\*Los corchetes **\[]** indican movimiento **relativo.** Sin corchetes es **absoluto)**







**------------------------------------------------------------------------------------**

**breve, pero se podria iterar con este?**

**' Con A1 — difícil de iterar Range("G2").Formula = "=65-F2"**



**R:** Si, se puede, pero es incomodo porque tienes que **construir el texto de la celda manualmente.**



|' Con A1 — tienes que concatenar la letra + número<br />For i = 2 To 10<br />    Range("H" \& i).Formula = "=65-G" \& i<br />Next i|
|-|



**vs**

|' Con R1C1 — solo mueves números<br />For i = 2 To 10<br />    Cells(i, 8).FormulaR1C1 = "=65-RC\[-1]"<br />Next i|
|-|



R1C1 gana porque **RC\[-1] nunca cambia -** siempre significa "1 columna a la izquierda", sin importar la fila. Con A1 tienes que reconstruir el string en cada iteración.





\----------------

Tambien se puede hacer:

###### **FormulaR1C1 Absoluta**



|For i = 2 To 10<br />    Cells(i, 8).FormulaR1C1 = "=65-R" \& i \& "C7"<br />Next i|
|-|



Asi **R** \& i va cambiando -> **R2C7, R3C7, R4C7...**



Pero ahi ya estas haciendo lo mismo que con A1, perdiendo la ventaja de R1C1. la gracia de **RC\[-1]** es que **no necesitas concetanar nada -** Se adapta solo.



















































###### **305. Formulas - Escribir La Misma Formula en un Rango de Celdas en VBA**





|**Sub EscribirFormulasEnRangosDeCeldas()<br />**'Escribiendo la misma fórmula en un conjunto de celdas<br /><br />    'Si escribimos en un conjunto de celdas, usando .Formula nuestros cálculos regulares funcionan<br />    Range("H2:H20").Formula = "=65-G2"<br /> <br />**End Sub**|
|-|







```vba

Range("H2:H20").Formula = "=65-G2"

```



Excel es inteligente — cuando asignas una fórmula con `.Formula` a un \*\*rango completo\*\*, automáticamente ajusta las referencias relativas por cada fila:



| Celda | Fórmula resultante |

|-------|-------------------|

| H2 | `=65-G2` |

| H3 | `=65-G3` |

| H4 | `=65-G4` |

| ... | ... |

| H20 | `=65-G20` |



Es como arrastrar la fórmula hacia abajo manualmente, pero en \*\*1 sola línea de código\*\*.



> Por eso el comentario dice "nuestros cálcu..." — iba a decir que los cálculos se ajustan solos por cada celda del rango.







































###### **306. Formulas - Usar las Funciones Incorporadas en Excel: Funciones Traduccion.pdf**



|Sub FuncionesDeHoja()<br />'Usando las fórmulas incorporadas en Excel<br /><br />    'Variable declarada a nivel local<br />    Dim Temporal As Integer<br /><br />    'Usando la función VLookup (BUSCARV) dentro del código<br />    Temporal = Application.WorksheetFunction.VLookup \_<br />                (Range("E2"), Range("O4:P8"), 2, False)<br /> <br /><br />End Sub|
|-|



**Application.WorksheetFunction**

Es el puente que permite usar funciones nativas de Excel dentro de VBA. Sin esto, VBA no reconoce VLookup directamente.



|Application          → Excel en sí<br />.WorksheetFunction   → "quiero usar una función de hoja"<br />.VLookup(...)        → la función específica|
|-|



**.VLookup(Range("E2"), Range("O4:P8"), 2, False)**

Es exactamente el BUSCARV que ya conoces, pero en VBA:



|**Argumento**|**Código**|**Significado**|
|-|-|-|
|Valor buscado|Range("E2")|Lo que buscas|
|Rango tabla|Range("O4:P8")|Dónde buscar|
|Columna|2|Devuelve la columna 2|
|Exacto|False|Coincidencia exacta|





**El \_ al final de la línea**

Es el salto de línea de VBA — indica que la instrucción continúa en la línea siguiente. Solo es visual, no afecta el código.



**Resultado:**

El valor encontrado por VLookup se guarda en **Temporal**. Luego puedes usarlo para mostrarlo, escribirlo en una celda, etc.









































###### **307. Formulas - Usar las Funciones Incorporadas con Rangos Definidos**



|**Sub FuncionesDeHoja2()<br /><br />**   'Variable declarada a nivel local<br />    Dim Temporal As Integer<br />    <br />    'Cargando un rango en una variable<br />    **MiRangoDeBusqueda** = Range("O4:P8")<br />    <br />    'Usando la función VLookup (BUSCARV) dentro del código<br />    Range("L5") = Application.WorksheetFunction.VLookup \_<br />                    (Range("E2"), **MiRangoDeBusqueda**, 2, False)<br /><br />    **Range("O11".Value = Temporal <- Podemos declarar asi tambien<br />End Sub**|
|-|



**Muy similar solo que ahora Range("O4:P8) ESTA DENTRO DE UNA VARIABLE**











**--------------------------------------------------------------------------------------------------------------------------------FORMULAS--------------------------------------------------------------------------------------------------------------------------------**



















**--------------------------------------------------------------------------------------------------------------------------------CAJAS--------------------------------------------------------------------------------------------------------------------------------**



###### **308. Cajas - Obtener Informacion con la Funcion InputBox en VBA: Mod\_80\_InputBoxes.txt**



|**Sub InputBoxes1()<br />**'Obtener información del usuario desde una InputBox (caja de información)<br /><br />'Declarar las variables<br />Dim Respuesta1 As String<br />Dim Respuesta2 As String<br />Dim MiString As String<br /><br /><br />'Obtener respuestas del usuario<br />Respuesta1 = InputBox("Por favor ingrese su nombre...", \_<br />                "Nombre")<br />Respuesta2 = InputBox("Por favor ingrese su apellido...", \_<br />                "Apellido")<br /><br />'Elabora una cadena de texto (string) con la información del usuario<br />MiString = "Es un placer conocerte, " \& Respuesta1 \_<br />                \& " " \& Respuesta2<br />                <br />'Escribe la string recién creada en la celda A1<br />Range("A1").Value = MiString<br /><br />**End Sub**|
|-|

































###### **309. Cajas - Manipular Mayúsculas y Minúsculas en VBA**



|Sub InputBoxes2()<br />'Obtener información del usuario desde una InputBox (caja de información)<br /><br />'Declarar las variables<br />Dim Respuesta1 As String<br />Dim Respuesta2 As String<br />Dim MiString As String<br /><br />'Obtener respuestas del usuario<br />Respuesta1 = InputBox("Por favor ingrese su nombre...", \_<br />                "Nombre")<br />Respuesta2 = InputBox("Por favor ingrese su apellido...", \_<br />                "Apellido")<br />                <br />\*\*Respuesta1 = UCase(Respuesta1)<br />Respuesta2 = LCase(Respuesta2)<br /><br />\*\*MiString = "Es un placer conocerte, " \& Respuesta1 \_<br />                \& " " \& Respuesta2<br />                <br />**MiString = Application.WorksheetFunction.Proper(MiString)<br /><br />**'Escribe la string recién creada en la celda A2<br />Range("A2").Value = MiString<br /><br />End Sub|
|-|







































###### **310 Cajas - Obtener Información con el Método InputBox en VBA**



|**Sub InputBoxes3()<br />**'Obtener información del usuario desde una InputBox (caja de información)<br /><br />'Declarar las variables<br /> Dim Respuesta1 As Range<br /> Dim MiUbicacion As String<br /><br /> Set Respuesta1 = Application.InputBox("Haga click en una celda", \_<br />                    "Seleccione la celda", Type:=8)<br />                <br />'Extraer la ubicación desde la información recolectada<br /> MiUbicacion = Respuesta1.Address<br /><br />**'https://docs.microsoft.com/es-es/office/vba/api/Excel.Application.InputBox<br /><br />End Sub**|
|-|



**Variables:**

|Dim Respuesta1 As Range      ' guarda una celda/rango<br />Dim MiUbicacion As String    ' guarda la dirección como texto|
|-|



**Respuesta 1** es tipo **Range** - no guarda texto ni numero, guarda **una celda.**



**---------------------------**

**Set** Cuando una variable es tipo **Range** (u objeto), no puedes usar **=** solo - necesitas **Set**



|' objetos → Set<br />Set Respuesta1 = Application.InputBox(...)<br /><br />' valores normales → sin Set<br />MiUbicacion = "texto"|
|-|



**-------------------------**

**Application.InputBox(..., Type:=8)**



|**Argumento**|**Valor**|**Significado**|
|-|-|-|
|Mensjae|**"Haga click en una celda"**|Texto que ve el usuario|
|Titulo|8|Le dice que espera una **celda** como respuesta|



El **Type:=8** es clave - transforma el InputBox nomal en un selector de celdas. 
El usuario hace click en una celda y esa celda queda guardada en **Respuesta1**



**-------------------------**

**.Address**

|MiUbicacion = Respuesta1.Address|
|-|



Extrae la dirección de la celda seleccionada como texto. Si el usuario clickeo B5 -> **MiUbicacion = "$B$5"**



**-------------------------**

**Flujo completo:**

|Aparece ventana → usuario clickea celda → <br />se guarda como Range → se extrae su dirección como String|
|-|



**-------------------------**

|**Type**|**Espera**|**Ejemplo retorno**|
|-|-|-|
|**Type:=1**|Número|**42**|
|**Type:=2**|Texto|**"Hola"**|
|**Type:=4**|Booleano|**True / False**|
|**Type:=8**|Rango/Celda|**Range("B5")**|



**Type:=3 no existe en VBA — saltea del 2 al 4.**



**Ejemplo:**

|' Type:=1 → espera número<br />Dim MiNumero As Integer<br />MiNumero = Application.InputBox("Ingresa tu edad", Type:=1)<br /><br />' Type:=2 → espera texto<br />Dim MiNombre As String<br />MiNombre = Application.InputBox("Ingresa tu nombre", Type:=2)|
|-|



Con **Type:=1** si el usuario escribe texto, Excel muestra error automáticamente — valida el tipo de dato solo.







































































###### **311. Cajas - Cajas de Mensajes Simples en VBA**



|<br />**Sub CajasDeMensajes1()<br />**'Muestra una caja de mensaje simple<br /><br />'Muestra la caja con el mensaje<br />MsgBox "Este es un mensaje simple", vbOKOnly, "Hola"<br /><br />**End Sub<br /><br />Sub CajasDeMensajes2()<br />**'Muestra una caja de mensaje simple con información de una celda<br /><br />'Muestra la caja con el mensaje<br />MsgBox Range("A1"), **vbOKOnly**, "Hola"<br /><br />**End Sub<br /><br />Sub CajasDeMensajes3()<br />**'Muestra una caja de mensaje usando las entradas del usuario<br /><br />    'Declarar las variables<br />    Dim Respuesta1 As String<br />    Dim Respuesta2 As String<br />    Dim MiString As String<br />    <br />    'Obtener la respuesta del usario<br />    Respuesta1 = InputBox("Por favor ingrese su nombre...", \_<br />                "Nombre")<br />    Respuesta2 = InputBox("Por favor ingrese su apellido...", \_<br />                "Apellido")<br />    <br />    'Elabora una cadena de texto (string) con la información del usuario<br />    MiString = "Es un placer conocerte, " \& Respuesta1 \_<br />                \& " " \& Respuesta2<br />                <br />    'Asignar la string nueva a la variable MiString<br />    MiString = Application.WorksheetFunction.Proper(MyString)<br />                    <br />    'Escribe la nueva string a la caja de mensajes<br />    MsgBox MyString, vbOKOnly, "Greetings"<br /><br /><br />**End Sub<br />**|
|-|





















































###### **312. Cajas - Cajas con Opciones en VBA**





**Sub CajasDeMensajes4()**

'Mostrar una caja de mensajes y devolver la respuesta a una variable



&#x20;   'Declara las variables

&#x20;   Dim MiRespuesta As String

&#x20;   

&#x20;   'Caja de mensajes con botones SI y NO

&#x20;   MiRespuesta = MsgBox("¿Quieres limpiar la hoja?", \_

&#x20;                       **vbYesNo**, "¿Limpiamos la hoja?")

&#x20;                       

&#x20;   'Si devuelve 6

&#x20;   'No devuelve 7

&#x20;   'Prueba qué botón se presionó

&#x20;   If MiRespuesta = 6 Then

&#x20;       'Limpia el contenido de la hoja

&#x20;       Cells.ClearContents

&#x20;   Else

&#x20;       'Termina el código

&#x20;       End

&#x20;   End If



**End Sub**





**--------------------------------------------------------------------------------------------------------------------------------CAJAS--------------------------------------------------------------------------------------------------------------------------------**

























**--------------------------------------------------------------------------------------------------------------------------------Arrays--------------------------------------------------------------------------------------------------------------------------------**





###### **313. Arrays - Introducción: Mod\_90\_Arrays.txt**



|Option Base 1   'Fuerza a losarrays a comenzar desde 1 (no cero)<br /><br />Sub ComoSeriaLaVidaSinArrays()<br /><br />'Declarar las variables<br />Dim MiVariable1 As String<br />Dim MiVariable2 As String<br />Dim MiVariable3 As String<br />Dim MiVariable4 As String<br />Dim MiVariable5 As String<br />Dim MiVariable6 As String<br />Dim MiVariable7 As String<br /><br />'Leer la información<br />MiVariable1 = Range("A1").Value<br />MiVariable2 = Range("A2").Value<br />MiVariable3 = Range("A3").Value<br />MiVariable4 = Range("A4").Value<br />MiVariable5 = Range("A5").Value<br />MiVariable6 = Range("A6").Value<br />MiVariable7 = Range("A7").Value<br /><br />'Escribir la información<br />Range("B1").Value = MiVariable1<br />Range("B2").Value = MiVariable2<br />Range("B3").Value = MiVariable3<br />Range("B4").Value = MiVariable4<br />Range("B5").Value = MiVariable5<br />Range("B6").Value = MiVariable6<br />Range("B7").Value = MiVariable7<br /><br /><br />End Sub|
|-|

































































###### **314. Arrays - Array Simple, Unidimensional y Dinamico en VBA**



|<br />**Sub Arrays1()<br />**'Un array simple y unidimencional<br /><br />    'Declarar las variables<br />    'Nota: 7 NO ES el número de elementos, es el LÍMITE SUPERIOR<br />    Dim MiArrayA(7) As String       'Establecer el array<br />    Dim MiContador As Integer       'Un contador simple para el loop<br />    <br />    'Selecciona la hoja correcta...<br />    'Nota: no es necesario seleccionar el comienzo del rango<br />    'Usamos el objeto Cells<br />    ShSimple.Select<br />    <br />    'Limpiar columna D<br />    Range("D:D").ClearContents<br />    <br />    **'Hacer loop para poner datos en ArrayA<br />**    For MiContador = 1 To 7<br />        'Cargar los datos (se incrementa cada vez que pasa por el loop)<br />        MiArrayA(MiContador) = Cells(MiContador, 1).Value<br />    Next<br />         <br />    **'Loop para escribir los datos desde ArrayA<br />**    For MiContador = 1 To 7<br />        Cells(MiContador, 4).Value = MiArrayA(MiContador)<br />    Next<br /><br />**End Sub<br />**|
|-|

|**Explicación del código:<br />**Dim MiArrayA(7) As String<br /><br />Crea un array de 8 posiciones (indices 0 al 7). El 7 es el **limite superior,** no la cantidad - por eso el comentario lo aclara. El índice 0 existe pero no se usa en este código.<br /><br />**Seleccionar hoja y limpiar:<br />**ShSimple.Select<br />Range("D:D").ClearContents<br /><br />Activa la hoja ShSimple y borra todo el contenido de la columna D antes de escribir.<br />|
|-|
|**Loop 1 — Cargar datos al array:<br />**For MiContador = 1 To 7<br />    MiArrayA(MiContador) = Cells(MiContador, 1).Value<br />Next<br /><br />Lee la columna A (columna 1) fila por fila y guarda cada valor en el array:<br />|

|**MiContador**|**Lee de**|**Guarda en**|
|-|-|-|
|1|A1|MiArrayA(1)|
|2|A2|MiArrayA(2)|
|...|...|...|
|7|A7|MiArrayA(7)|



**Loop 2 — Escribir desde el array:**

|**For** MiContador = 1 To 7<br />    Cells(MiContador, 4).Value = MiArrayA(MiContador)<br />**Next**|
|-|



Toma lo que esta en el array y lo escribe en la columna D (columna 4):



|**MiContador**|**Lee de**|**Escribe en**|
|-|-|-|
|1|MiArrayA(1)|D1|
|2|MiArrayA(2)|D2|
|...|...|...|
|7|MiArrayA(7)|D7|



**Flujo completo:**

|Columna A → \[array en memoria] → Columna D|
|-|



Es esencialmente un **copy-paste programático** pasando por memoria intermedia.





**--------------------**

**Explicación de la transcripción**

|**¿Qué es un array estático unidimensional?<br />- Estático →** tamaño fijo, no cambia. Si tienes 7 colores, siempre serán 7.<br />**- Unidimensional →** una sola columna de datos (solo colores). Si tuvieras color + edad + email necesitarías más dimensiones.|
|-|



**El problema del índice 0**

|Dim MiArrayA(7) As String|
|-|

Esto crea **8 espacios** (0 al 7), pero el loop solo usa del 1 al 7 — el espacio 0 queda vacío y desperdiciado.



**Solución:** agregar **Option Base 1** al inicio del módulo:

|Option Base 1|
|-|



**Desventaja importante de arrays estáticos**

**R:** Si cargas millones de datos y luego eliminas el array, la memoria RAM sigue ocupada. Los arrays dinámicos sí liberan memoria.



**Limitación del array estático**

Si agregas un 8vo color en la columna A, el array no lo captura porque está declarado para 7. La próxima lección resuelve esto con arrays dinámicos que se redimensionan solos.



**-------------------------**

**¿Como se ven para los estáticos y dinámicos?**

**Estático** — porque el tamaño está fijo desde la declaración:

|Dim MiArrayA(7) As String  ' ← número fijo, no cambia|
|-|



**El dinámico se vería así:**

|Dim MiArrayA() As String  ' ← sin número, se redimensiona después<br />ReDim MiArrayA(MiContador) ' ← se ajusta según los datos|
|-|





**-----------------------**

**entonces si elimino estático sigue ocupando espacio? como se ve eso?**

**R:**

Sí, la memoria queda ocupada aunque el array ya no exista en el código. No lo "ves" directamente en Excel, pero conceptualmente:



**Estático — memoria atrapada:**

|Dim MiArrayA(7) As String  ' ocupa espacio<br />' ... usas el array ...<br />' termina la Sub → el array desaparece del código<br />' pero la RAM sigue reservada, no se libera|
|-|



**Dinámico — memoria liberada:**

|Dim MiArrayA() As String<br />ReDim MiArrayA(7)<br />' ... usas el array ...<br />Erase MiArrayA  ' ← libera la memoria explícitamente|
|-|



**¿Cómo "verías" el problema?**

No lo ves en Excel directamente. Lo notarías si:



* Tienes arrays con **millones de datos**
* El archivo empieza a ir **lento**
* El **Administrador de tareas** muestra que Excel consume mucha RAM aunque hayas "terminado" de usar los datos





En la práctica con 7 elementos como en el ejemplo, es insignificante. El problema aparece en proyectos grandes con muchos datos en memoria.





















































###### **315. Arrays - Array Simple, Unidimensional y Dinamico en VBA**



|**Sub Arrays2()<br />**'Un array dinámico simple y unidimensional<br /><br />    'Declarar las variables<br />    'Nota: 7 NO ES el número de elementos, es el LÍMITE SUPERIOR<br />    Dim MiArrayB() As String        'Establecer el array<br />    Dim MiContador As Integer       'Un contador simple para el loop<br />    Dim MiContadorDeFilas As Long   'Lleva la cuenta de filas con información<br />       <br />    'Selecciona la hoja correcta...<br />    'Nota: no es necesario seleccionar el comienzo del rango<br />    'Usamos el objeto Cells<br />    ShSimple.Select<br />    <br />    'Limpiar columna D<br />    Range("D:D").ClearContents<br />    <br />    'Encuentra el número de fila de la última celda no vacía<br />    MiContadorDeFilas = Range("A1048576").End(xlUp).Row<br />    <br />    'Redimensiona el array (ahora conocemos su tamaño)<br />    ReDim MiArrayB(MiContadorDeFilas)<br />    <br />    'Hacer loop para poner datos en ArrayB<br />    For MiContador = 1 To MiContadorDeFilas<br />        'Cargar los datos (se incrementa cada vez que pasa por el loop)<br />        MiArrayB(MiContador) = Cells(MiContador, 1).Value<br />    Next<br />         <br />    'Loop para escribir los datos desde ArrayB<br />    For MiContador = 1 To MiContadorDeFilas<br />        Cells(MiContador, 4).Value = MiArrayB(MiContador)<br />    Next<br />    <br />    'Destruir el Array<br />    Erase MiArrayB<br /><br />**End Sub<br />**|
|-|



|La transcripción explica el **array dinámico.** Los puntos clave:<br /><br />**Diferencia principal con el estático:<br />**' Estático — tamaño fijo<br />Dim MiArrayA(7) As String<br /><br />' Dinámico — tamaño vacío, se define después<br />Dim MiArrayB() As String<br /><br />|
|-|





**As Variant** vs **As String**



* As String → solo texto, más eficiente en memoria
* As Variant → acepta cualquier cosa (texto, números, etc.) — recomendado para arrays bidimensionales o cuando no sabes qué tipo de dato vendrá



**MiContadorDeFilas** — **contar filas dinámicamente:**

Va hasta la fila 1.000.000 y **sube** hasta encontrar texto — así detecta cuántas filas tienen datos sin importar si son 7 o 1000.





**ReDim — redimensionar:**

ReDim MiArrayB(MiContadorDeFilas)



Ahora el array sabe cuántos espacios necesita. Si había 8 filas → 8 espacios. Si hay 10 → 10.



\-------------

**Erase — liberar memoria:**

Erase MiArrayB  ' libera RAM ✓

' MiArrayA sigue ocupando memoria porque es estático ✗



**La ventaja real:**

Si agregas 2 colores más → el array se redimensiona solo y captura los 10. El estático seguiría mostrando solo 7.





\-------------

|For fila = 1 To 3<br />    For columna = 1 To 3<br />        Cells(fila, columna).Value = MiArray(fila, columna)<br />    Next columna<br />Next fila<br /><br />**Loop anidado -** El de columnas gira completo por cada fila:<br /><br />fila=1, columna=1 → rojo<br />fila=1, columna=2 → 30<br />fila=1, columna=3 → calle A<br />fila=2, columna=1 → amarillo<br />...<br /><br />|
|-|



Un loop por cada dimensión del array.





























































###### **316. Arrays - Array Simple, Bidimensional y Estatico en VBA**



|**Sub Arrays3()<br />**'Un array simple estático de dos dimensiones<br /><br />    'Declarar las variables<br />    'Nota: 7 NO ES el número de elementos, es el LÍMITE SUPERIOR<br />    Dim MiArrayC(7, 2) As Variant   'Declarar el array<br />    Dim MiLoopExterno As Integer    'Un contador simple para el loop<br />    Dim MiLoopInterno As Integer    'Un contador simple para el loop<br />       <br />    'Selecciona la hoja correcta...<br />    'Nota: no es necesario seleccionar el comienzo del rango<br />    'Usamos el objeto Cells<br />    ShSimple.Select<br />    <br />    'Limpiar columnas D y E<br />    Range("D:E").ClearContents<br />    <br />    'Hacer loop para poner datos en ArrayC<br />    For MiLoopExterno = 1 To 7<br />        For MiLoopInterno = 1 To 2<br />            'Cargar los datos (se incrementa cada vez que pasa por el loop)<br />            MiArrayC(MiLoopExterno, MiLoopInterno) = \_<br />              Cells(MiLoopExterno, MiLoopInterno).Value<br />        Next    'Loop interno<br />    Next    'Loop externo<br />         <br />    'Loop para escribir los datos desde ArrayC<br />    For MiLoopExterno = 1 To 7<br />        For MiLoopInterno = 1 To 2<br />            'Cargar los datos (se incrementa cada vez que pasa por el loop)<br />            'Nota: el +3 nos lleva a la columna D<br />            Cells(MiLoopExterno, MiLoopInterno + 3).Value = \_<br />                            MiArrayC(MiLoopExterno, MiLoopInterno)<br />              <br />        Next    'Loop interno<br />    Next    'Loop externo<br /><br />**End Sub<br />**|
|-|





































###### **317. Arrays - Array Simple, Bidimensional y Dinámico en VBA**



|<br />**Sub Arrays4()<br />**'Lee una tabla completa dinámicamente<br /><br />'Declarar las variables<br />Dim **MiArrayD**() As Variant       'El Array<br />Dim CuentaFilas As Integer      'Lleva la cuenta del número de filas en el array<br />Dim CuentaColumnas As Integer   'Lleva la cuenta del número de columnas en el array<br /><br />'Carga el array<br />'Nota: La hoja de origen no fue seleccionada<br />'Se especifica antes del objeto Range<br />**MiArrayD** = ShDatosVentas.Range("A6").CurrentRegion<br /><br />'Obtener el número de filas. Es la 1ra dimensión del array<br />CuentaFilas = UBound(MiArrayD)<br />'Obtener el número de filas. Es la 2da dimensión del array<br />CuentaColumnas = UBound(MiArrayD, 2)<br /><br />'Seleccionar la hoja destino por nombre vb<br />ShEscribeAqui.Select<br />'El rango se especifica usando Cells<br />'Cells(1,1) significa que la primera celda es A1<br />'Y Cells(CuentaFilas, CuentaColumnas) nos da la última celda<br />Range(Cells(1, 1), Cells(CuentaFilas, CuentaColumnas)) = MiArrayD<br /><br />End Sub<br />|
|-|



\------------------------------------------------------------------------

**Declaración:**

|Dim MiArrayD() As Variant|
|-|



Variant porque la tabla tiene texto Y números mezclados. Sin tamaño porque es dinámico.



**Cargar tabla completa de una sola vez:**

|MiArrayD = ShDatosVentas.Range("A6").CurrentRegion|
|-|



* **Range("A6")** → celda de inicio
* **.CurrentRegion** → detecta automáticamente toda la tabla conectada a A6 (hasta donde haya datos)
* No necesita **ReDim -** se redimensiona solo al asignar el rango



\-----------------------

**UBound — obtener tamaño del array:**

|CuentaFilas    = UBound(MiArrayD)     ' dimensión 1 → filas<br />CuentaColumnas = UBound(MiArrayD, 2)  ' dimensión 2 → columnas|
|-|



**UBound** devuelve el **límite superior** de cada dimensión:

* Sin segundo parámetro -> dimension 1 (filas)
* Con**, 2 ->** dimension 2 (columnas)



**Escribir en hoja destino:**

|ShEscribeAqui.Select<br />Range(Cells(1,1), Cells(CuentaFilas, CuentaColumnas)) = MiArrayD|
|-|



Define el rango destino dinámicamente:

* **Cells(1,1) ->** A1 (inicio)
* **Cells(CuentaFilas, CuentaColumnas) ->** ultima celda según tamaño del array



|ShEscribeAqui.Select<br />Range(Cells(1,1), Cells(CuentaFilas, CuentaColumnas)) = MiArrayD<br /><br />**ShEscribeAqui.Select** — activa la hoja destino primero.<br /><br />-------------<br />**Range(Cells(1,1), Cells(CuentaFilas, CuentaColumnas))<br />**Define un rango usando **dos esquinas:<br />**Cells(1, 1)                    → esquina superior izquierda (A1)<br />Cells(CuentaFilas, CuentaColumnas) → esquina inferior derecha<br /><br />Si la tabla tiene 10 filas y 5 columnas:<br />Cells(1,1)   = A1   ← inicio<br />Cells(10, 5) = E10  ← fin<br /><br />Rango resultante = A1:E10<br /><br />-------------<br />**= MiArrayD<br />**Vuelca todo el array de una vez en ese rango. Sin loop, sin celda por celda — Excel llena todo solo.<br /><br />**Visualmente:<br />**A1  ←───────────────┐<br />                     │  Range(Cells(1,1), Cells(10,5))<br />E10 ←───────────────┘<br /><br />|
|-|









\------------------------

Flujo completo:

|ShDatosVentas            memoria            ShEscribeAqui<br />Tabla completa  →  \[array bidimensional]  →  Se escribe sola<br />(CurrentRegion)      (Variant, dinámico)      (sin loop)|
|-|





















































###### **318. Arrays - Extraer Información a Pedido del Usuario en VBA**



Para optimziar el tema del depurador le damos a 
1. Depurador

2\. Seleccionamos la linea que nos interesa deputar

3\. Seleccionamos Ejecutar hasta el cursor



|**Sub Arrays5()<br />**    'Lee una tabla completa dinámicamente<br />    'y devuelve un resultado específico en una caja de mensajes<br /> <br />    'Declarar las variables<br />    Dim MiArrayE() As Variant       'El Array<br />    Dim CuentaFilas As Integer      'Lleva la cuenta del número de filas en el array<br />    Dim CuentaColumnas As Integer   'Lleva la cuenta del número de columnas en el array<br />    Dim Contador As Integer         'Un contador simple<br />    Dim MiCategoria As String       'Guarda la categoría del usuario<br />    Dim MiSuma As Variant           'Lleva la cuenta de la suma<br />    Dim MiRespuesta As Variant      'Para el mensaje de "Vuelve a intentarlo"<br /> <br />    'Cargar el array<br />    'Nota: la hoja de origen no fue seleccionada<br />    'se especifica antes del objeto Range<br />    MiArrayE = ShDatosVentas.Range("A6").CurrentRegion<br /> <br />    'Obtener el número de filas. Es la 1ra dimensión del array<br />    **CuentaFilas** = UBound(MiArrayE)<br />    'Obtener el número de filas. Es la 2da dimensión del array<br />    CuentaColumnas = UBound(MiArrayE, 2)<br /> <br /> <br />**StartOver:<br />** <br />    'Obtener la categoría del usuario<br />    MiCategoria = LCase(InputBox("¿Qué categoría desea sumar?", \_<br />                                        "Seleccione categoría"))<br /> <br />    'Loop para encontrar coincidencias<br />    For Contador = 1 To **CuentaFilas<br />**        If LCase(MiArrayE(Contador, 5)) = MiCategoria Then<br />            MiSuma = MiSuma + MiArrayE(Contador, 7)<br />        End If<br />    Next Contador<br /> <br />    'Chequear para ver si encontró un valor<br />    If MiSuma = 0 Then<br />        MsgBox "No se encontró un valor", vbCritical, "Selección inválida"<br />        End<br />    End If<br /> <br />    MiRespuesta = MsgBox("La ganancia total en " \& MiCategoria \& " fue:" \_<br />                        \& vbNewLine \& Format(MiSuma, "Pesos") \& vbNewLine \_<br />                            \& "¿Quiere consultar por otra categoría?", \_<br />                                vbYesNo, "¡Resultado encontrado!")<br /> <br />    'Resetear MiSuma a cero<br />    MiSuma = 0<br /> <br />    If MiRespuesta = vbYes Then GoTo StartOver<br /><br />End Sub|
|-|



**StartOver:** es una etiqueta — marca un punto en el código al que puedes volver con GoTo.

|StartOver:          ' ← marca este punto<br />    ...código...<br />    If MiRespuesta = vbYes Then GoTo StartOver  ' ← vuelve aquí|
|-|



Es básicamente un **loop manual:**

|¿Quiere consultar otra categoría?<br />├── Sí → GoTo StartOver → vuelve a pedir categoría<br />└── No → termina|
|-|



GoTo es considerado mala práctica en programación moderna porque hace el código difícil de seguir. Lo correcto sería usar un Do While o Do Until, pero para macros simples funciona.



\------------

**la etiqueta puede tener cualquier valor?**

**R:**

Sí, cualquier nombre, con dos reglas:



1. Debe terminar con : al declararse

2\. No puede tener espacios



|' Válidos<br />StartOver:<br />Reiniciar:<br />MiEtiqueta:<br />Loop1:<br /><br />' Inválidos<br />Start Over:    ' ← tiene espacio<br />1Start:        ' ← empieza con número|
|-|





Y el GoTo la llama sin los dos puntos:

|GoTo StartOver   ' ← sin ":"<br />GoTo Reiniciar   ' ← sin ":"|
|-|













































###### **319. Arrays - Hacer BUSCARV en un Array en VBA**



|**Sub Arrays6()<br />**    'Lee una tabla completa dinámicamente<br />    'y devuelve un resultado específico en una caja de mensajes usando BuscarV (Vlookup)<br />    <br />    'Declarar las variables<br />    Dim MiArrayF() As Variant   'El Array<br />    Dim MiCategoria As String   'Retiene la categoría ingresada<br />    Dim MiNombre As String      'Retiene el valor devuelto del VLOOKUP<br />    Dim MiRespuesta As Variant  'Para el mensaje de "Vuelve a intentarlo"<br />    <br />    'Cargar el array<br />    'Nota: la hoja de origen no fue seleccionada<br />    'se especifica antes del objeto Range<br />    MiArrayF = ShTablaHR.Range("A6").CurrentRegion<br />   <br />StartOver:<br />   <br />    'Obtener la categoría ingresada<br />    MiCategoria = InputBox("Por favor ingrese el número de empleado", \_<br />                                        "Empleado #")<br />                                        <br />    'Usar VLookup para devolver un valor<br />    MiNombre = Application.WorksheetFunction.VLookup \_<br />        (MiCategoria, MiArrayF, 2, False)<br />    <br />    MiRespuesta = MsgBox("El nombre de este empleado es:" \_<br />                \& vbNewLine \& MiNombre \& vbNewLine \_<br />                    \& "¿Quiere consultar por otro empleado?", \_<br />                                vbYesNo, "¡Resultado encontrado!")<br />    <br />    <br />    If MiRespuesta = vbYes Then GoTo StartOver<br /><br />**End Sub**|
|-|





**Flujo de lo que hace:**

1. Carga la tabla de RRHH **(ShTablaHR)** en **MiArrayF**

2\. Pide un **número de empleado** via InputBox

3\. Usa **VLookup** para buscar ese número en el array y devuelve el **nombre** (columna 2)

4\. Muestra el resultado en un MsgBox

5\. Pregunta si quiere consultar otro → **vbYes** → **GoTo StartOver**



**La diferencia clave con Arrays5:**



|**Arrays5**|**Arrays6**|
|-|-|
|Loop manual con For|VLookup directo|
|Suma valores|Busca un valor específico|



En lugar de iterar fila por fila, delega la búsqueda directamente a VLookup sobre el array en memoria — más corto y eficiente.























###### **320: ACTIVIDAD PRACTICA #4 - Caja de herramientas del programador: Caja de Herramientas del Programador.xlsm**



**Mi solución:**



|Option Base 1<br /><br />Sub ExtractorPorCiudad()<br /><br />    ' Variables<br />    Dim MiArray() As Variant<br />    Dim MiCiudad As String<br />    Dim CuentaFilas As Long<br />    Dim Contador As Long<br />    Dim FilasEncontradas As Long<br />    Dim HojaNueva As Worksheet<br /><br />    ' Cargar tabla completa en array<br />    MiArray = Hoja1.Range("A1").CurrentRegion<br /><br />    ' Obtener total de filas<br />    CuentaFilas = UBound(MiArray)<br /><br />    ' Pedir ciudad al usuario<br />    MiCiudad = LCase(InputBox("Ingrese la ciudad a buscar:", "Buscar Ciudad"))<br /><br />    ' Contar coincidencias primero<br />    FilasEncontradas = 0<br />    For Contador = 2 To CuentaFilas<br />        If LCase(MiArray(Contador, 7)) = MiCiudad Then<br />            FilasEncontradas = FilasEncontradas + 1<br />        End If<br />    Next Contador<br /><br />    ' Validar si encontró algo<br />    If FilasEncontradas = 0 Then<br />        MsgBox "No se encontraron clientes en: " \& MiCiudad, vbCritical, "Sin resultados"<br />        End<br />    End If<br /><br />    ' Crear array de resultados (bidimensional y dinámico)<br />    Dim MiResultado() As Variant<br />    ReDim MiResultado(FilasEncontradas, 2)<br /><br />    ' Llenar array con coincidencias<br />    Dim FilaResultado As Long<br />    FilaResultado = 0<br />    For Contador = 2 To CuentaFilas<br />        If LCase(MiArray(Contador, 7)) = MiCiudad Then<br />            FilaResultado = FilaResultado + 1<br />            MiResultado(FilaResultado, 1) = MiArray(Contador, 2) ' Nombre<br />            MiResultado(FilaResultado, 2) = MiArray(Contador, 4) ' Dirección<br />        End If<br />    Next Contador<br /><br />    ' Crear hoja nueva<br />    Set HojaNueva = Sheets.Add<br />    HojaNueva.Name = MiCiudad<br /><br />    ' Escribir encabezados<br />    HojaNueva.Cells(1, 1).Value = "Nombre Completo"<br />    HojaNueva.Cells(1, 2).Value = "Dirección"<br /><br />    ' Volcar array en hoja nueva<br />    HojaNueva.Range(Cells(2, 1), Cells(FilasEncontradas + 1, 2)) = MiResultado<br /><br />    MsgBox "Se encontraron " \& FilasEncontradas \& " clientes en " \& MiCiudad, vbInformation, "Listo"<br /><br />End Sub|
|-|





**PASO 3 — Ejecutar**



1. Cierra el editor VBA

2\. Alt + F8 → selecciona ExtractorPorCiudad → Ejecutar

3\. Escribe una ciudad: Málaga, Córdoba, Sevilla o Cádiz

4\. Se crea una hoja nueva con ese nombre y los clientes filtrados ✓







\------

**La solución del instructor:**





|Sub GenerarListado()<br /><br />Dim Ciudad As String 'Declaramos la variable que contiene la ciudad ingresada por el usuario<br />Dim Contador As Long 'Contador que va aumentando en +1 cada vez que encuentra una coincidencia<br />Dim CuentaTotal As Long 'Contador que marca el límite superior de coincidencias para detener el loop y dimensionar el array (cantidad total de veces que aparece la ciudad en nuestra base de datos)<br />Dim BDClientes() As String 'Array bidimensional que almacena nombre y dirección de los clientes<br /><br />'Solicitamos al usuario que ingrese un nombre de ciudad a través de un InputBox y almacenamos la elección en la variable ciudad:<br />Ciudad = Application.InputBox("Ingrese el nombre de la ciudad a partir del cual desea generar la extracción:", "Extracción de datos de clientes")<br /><br />'Utilizamos la función incoporada de Excel CountIf (CONTAR.SI), para verificar la cantidad de veces que el nombre de la ciudad aparece en la base de datos<br />'Esta cantidad total la utilizaremos para redimensionar el array a través de su límite superior, y para detener la ejecución del loop una vez que halló todas las<br />'coincidencias, evitando que se ejecute más veces que las necesarias<br />CuentaTotal = Application.WorksheetFunction.CountIf(Range("G1:G1000"), Ciudad)<br /><br />'Redimensionamos el array con el límite superior hallado (como la base es 0, corremos el límite superior una posición hacia abajo utilizando -1)<br />ReDim BDClientes(CuentaTotal - 1, 1)<br /><br />'Nos posicionamos en la celda de partida, desde allí verificaremos la columna G en búsqueda de coincidencias<br />Range("G1").Select<br /><br />'Iniciamos el loop: se ejecutará mientras la variable Contador sea menor que CuentaTotal. Contador aumenta +1 cada vez que se encuentra una coincidencia<br />Do While Contador < CuentaTotal<br /><br />    'Prueba lógica: Si el valor de la celda es igual a la ciudad elegida, almacenar esta línea (nombre + dirección) en el array bidimensional<br />    If ActiveCell.Value = Ciudad Then<br />    <br />    BDClientes(Contador, 0) = ActiveCell.Offset(0, -5).Value 'El nombre se encuentra 5 columnas a la izquierda de la celda activa<br />    BDClientes(Contador, 1) = ActiveCell.Offset(0, -3).Value 'La dirección se encuentra 3 columnas a la izquierda de la celda activa<br />    Contador = Contador + 1 'Hallada la coincidencia, Contador aumenta en +1<br />    <br />    End If 'Si no se encuentra coincidencia, la prueba lógica finaliza inmediatamente sin cargar información en el array ni aumentar la variable Contador, y se prosigue con la siguiente línea<br />    <br />    ActiveCell.Offset(1, 0).Select 'Avanzamos a la siguiente fila<br /><br />Loop 'El loop se repite hasta que se encuentren todas las coincidencias<br /><br />'Al finalizar el loop, se agrega una nueva hoja al final<br />Worksheets.Add After:=ActiveWorkbook.Worksheets(ActiveWorkbook.Worksheets.Count)<br /><br />'Agregamos encabezados<br />Range("A1").Value = "Nombre"<br />Range("B1").Value = "Dirección"<br /><br />'Volcamos el contenido del array BDClientes<br />Range(Cells(2, 1), Cells(1 + CuentaTotal, 2)).Value = BDClientes<br /><br />End Sub<br />|
|-|





**Explicación paso a paso:**



|**PASO 1 — Declarar variables:<br />**Dim Ciudad As String<br />Dim Contador As Long<br />Dim CuentaTotal As Long<br />Dim BDClientes() As String<br /><br />Ciudad → guarda lo que escribe el usuario<br />Contador → cuenta coincidencias encontradas<br />CuentaTotal → total de veces que aparece la ciudad<br />BDClientes() → array dinámico que guardará nombre + dirección<br /><br />**PASO 2 — Pedir ciudad al usuario:<br />**Ciudad = Application.InputBox("Ingrese el nombre de la ciudad...", "Extracción")<br />Abre un InputBox y guarda lo que escribe el usuario en Ciudad.<br /><br />**PASO 3 — Contar cuántas veces aparece la ciudad:<br />**CuentaTotal = Application.WorksheetFunction.CountIf(Range("G1:G1000"), Ciudad)<br /><br />Usa CountIf para saber cuántas filas coinciden con la ciudad. Ej: si hay 25 clientes en Málaga → CuentaTotal = 25.<br /><br />**PASO 4 — Dimensionar el array:<br />**ReDim BDClientes(CuentaTotal - 1, 1)<br /><br />Crea el array con exactamente el tamaño necesario:<br /><br />CuentaTotal - 1 → filas (base 0, por eso el -1)<br />1 → 2 columnas (índice 0 = nombre, índice 1 = dirección)<br /><br />**PASO 5 — Posicionarse en celda de inicio:<br />**Range("G1").Select<br />Se para en G1 para comenzar a bajar fila por fila buscando coincidencias.<br /><br />**PASO 6 — Loop principal:<br />**Do While Contador < CuentaTotal<br />    If ActiveCell.Value = Ciudad Then<br />        BDClientes(Contador, 0) = ActiveCell.Offset(0, -5).Value  ' Nombre (col B)<br />        BDClientes(Contador, 1) = ActiveCell.Offset(0, -3).Value  ' Dirección (col D)<br />        Contador = Contador + 1<br />    End If<br />    ActiveCell.Offset(1, 0).Select<br />Loop<br /><br />Cada iteración:<br />¿ActiveCell = Ciudad?<br />├── SÍ → guarda nombre y dirección en array → Contador +1<br />└── NO → no hace nada<br />→ baja 1 fila → repite hasta que Contador = CuentaTotal<br /><br />Offset(0, -5) desde G → va 5 columnas izquierda → llega a B (Nombre)<br />Offset(0, -3) desde G → va 3 columnas izquierda → llega a D (Dirección)<br /><br />**PASO 7 — Crear hoja nueva al final:<br />**Worksheets.Add After:=ActiveWorkbook.Worksheets(ActiveWorkbook.Worksheets.Count)<br /><br />Agrega una hoja nueva al final del libro.<br /><br /><br />**PASO 8 — Encabezados y volcar array:<br />**Range("A1").Value = "Nombre"<br />Range("B1").Value = "Dirección"<br />Range(Cells(2, 1), Cells(1 + CuentaTotal, 2)).Value = BDClientes<br /><br />Escribe los encabezados y vuelca todo el array de una vez desde A2.<br /><br />**Flujo completo:<br />**Usuario escribe ciudad<br />       ↓<br />CountIf cuenta coincidencias → dimensiona array<br />       ↓<br />Loop recorre columna G fila por fila<br />       ↓<br />Coincidencia → guarda en array con Offset<br />       ↓<br />Encontró todas → sale del loop<br />       ↓<br />Crea hoja nueva → vuelca array ✓<br />|
|-|









