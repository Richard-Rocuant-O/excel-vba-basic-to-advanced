###### **233. Meta del día**

**15 Reglas de la Programación:**

1. **Trabaja con archivos de respaldo. No hay "deshacer"**















































###### **234. Introducción al Panel y Creación de Tu Primera Macro : archivo 234. Introducción al Panel y Creación de Tu Primera Macro.xlsm**

En esta sección vamos a:

1. Conocer el editor de macros
2. Crear una macro simple



**¿Que es una macro?
R:** Una serie de ordenes programadas



**Formas de acceder a la macro**

**1ra forma:** ALT + F11

**2da forma:** Pestaña del programador -> click en **Visual Basic**



**Como grabar una macro?**

**1ra manera:** Pestaña del programador -> grabar macro

**2da manera:** Pestaña de vista -> click en Macros -> grabar macros

**3da manera:** en la barra inferior en donde puedes hacer click en grabar macro



**Reglas para nombres de macros:**

1. Hasta 255 caracteres
2. Sin espacios
3. Comienza con letras
4. Nombre único





**Grabar Macro Configuraciones:**

**Nombre de la macro:** ResaltarMisFormulas

**Guardar macro en:** Este libro

**Descripción:** Pintar de amarillo las formulas del libro



Pulsar en **Aceptar**

Vamos a:

1. Inicio
2. Buscar y seleccionar
3. Ir a Especial
4. Check Celdas con formulas

&#x20;   4.1 Check Numeros



Ahora todas las celdas que tienen formulas y no números simples escritos se han pintado se han seleccionado



Lo pintamos con el botón de relleno.



**3 manera de detener la grabación de una macro:**

**3.1** en la barra inferior en donde puedes detener la macro

**3.2** Vista -> macros -> deterner grabación

**3.3** Programador -> Detener grabación



Para editar la macro vamos a programador -> visual basic





y ahora **como ejecutamos esta macro:**

1. Vamos a programador -> visual basic -> seeccionamos modulo -> y a F5

2\. Vista -> Macros -> ver macros -> le damos click a Ejecutar

3\. Vamos a programador -> Macros (nos sale la misma ventana que el paso 2) -> damos a ejecutar

4\. ultima forma de ejecutar una macro es asignarle la función a un botón:

**Las macros no pueden deshacer la accion**















































###### **235. Guardar libros que Contienen Macros en Excel**

1. **.xlsx:** Como habitualmente se guardan los archivos en excel

**2. .xlsm:** libro de excel habilitado para macros (la m es la m de macros)



Medida de seguridad propia de office que hace que cuando una macro esta contenida dentro de un archivo excel, la deshabilita porque muchas macros pueden tener contenido malicioso

























###### **236. Reubicar Macros en Excel | (Archivo: 234. Introducción al Panel y Creación de Tu Primera Macro)**

**2da macro:** Quitar el relleno a todas las demás celdas (proceso inverso que la primera)



Descripción: Elimina relleno de las celdas



**Asi nos quedaría la formula (2 macros en un solo modulo):**



|Sub ResaltarMisFormulas()<br />'<br />' ResaltarMisFormulas Macro<br />' Pintar de amarillo las formulas del libro<br />'<br /><br />'<br />    Selection.SpecialCells(xlCellTypeFormulas, 1).Select<br />    With Selection.Interior<br />        .Pattern = xlSolid<br />        .PatternColorIndex = xlAutomatic<br />        .Color = 65535<br />        .TintAndShade = 0<br />        .PatternTintAndShade = 0<br />    End With<br />End Sub<br />Sub EliminarRelleno()<br />'<br />' Macro5 Macro<br />' Elimina relleno de las celdas<br />'<br /><br />'<br />    Cells.Select<br />    With Selection.Interior<br />        .Pattern = xlNone<br />        .TintAndShade = 0<br />        .PatternTintAndShade = 0<br />    End With<br />    Range("A1:E1").Select<br />End Sub<br />|
|-|

































###### **237. Ejecutar Cada Linea de Código con el Depurador en Excel | (Archivo: 234. Introducción al Panel y Creación de Tu Primera Macro)**

lo primero que hacemos es cerrar la ventana de proyectos y propiedades.

Para recuperarlo vamos a

1. Ver
2. Check "Explorador de Proyectos"
3. Check "Ventana Propiedades"



Vamos a Depuracion -> Paso a paso por instrucciones (F8)



**Ir agregando comentarios**

|Sub ResaltarMisFormulas()<br />'<br />' ResaltarMisFormulas Macro<br />' Pintar de amarillo las formulas del libro<br />'<br /><br />    'Esta linea selecciona todas las celdas que contienen formulas<br />    Selection.SpecialCells(xlCellTypeFormulas, 1).Select<br />    With Selection.Interior<br />        .Pattern = xlSolid<br />        .PatternColorIndex = xlAutomatic<br />        'Esta linea elije el color de relleno<br />        .Color = 65535<br />        .TintAndShade = 0<br />        .PatternTintAndShade = 0<br />    End With<br />End Sub|
|-|





















































###### **238. Ejecutar Cada Linea de Código con el Depurador en Excel | (Archivo: 234. Introducción al Panel y Creación de Tu Primera Macro)**



**Objetivo de la clase:** Avanzar con la comprension de como afecta la composicion del codigo de una macro en el comportamiento que tiene luego al ejecutarla.



**SUB ResaltarMisFormulas()**



1. Eliminamos primero los comentarios
2. Selection.SpecialCells(xlCellTypeFormulas, 1).Select



\[explicar aca en la transcripcion]



3.With Selection.Interior

&#x20;  .Pattern = xlSolid

&#x20;  .PatternColorIndex = xlAutomatic

&#x20;  .Color = 65535

&#x20;  .TintAndShade = 0

&#x20;  .PatternTintAndShade = 0

&#x20;End With



With lo que hace es agrupar diferentes funciones, opciones dentro de la seleccion specialcells que ya teniamos, y ahora dentro de Selection



\*\*Selecction.Interior (\*\*todo lo que sigue a continuacion esta en el interior de la seleccion)



Dividimos lo del with en **modo extenso (el with nos facilita en escribirlo en modo compacto)**





**Sub EliminarRelleno()**



**1ra observacion:**

Sub EliminarRelleno()

&#x20;   Cells.Select

&#x20;   With Selection.Interior

&#x20;       .Pattern = xlNone

&#x20;       .TintAndShade = 0

&#x20;       .PatternTintAndShade = 0

&#x20;   End With

&#x20;   Range("A1:E1").Select

End Sub







**2da observacion:**

Sub EliminarRelleno()

&#x20;   Cells.Select 'Si hace algo

&#x20;   With Selection.Interior

&#x20;       .Pattern = xlNone 'Si hace algo

&#x20;       .TintAndShade = 0 'No hace nada

&#x20;       .PatternTintAndShade = 0 'No hace nada

&#x20;   End With

&#x20;   Range("A1:E1").Select

End Sub





**3ra observacion:**

Sub EliminarRelleno()

&#x20;   Cells.Select

&#x20;   Selection.Interior.Pattern = xlNone

&#x20;   Range("A1:E1").Select

End Sub



**Para SubResaltarMisFormulas()**

&#x20;  Selection.SpecialCells(xlCellTypeFormulas, 1).Select
With Selection.Interior

&#x20;      .Pattern = xlSolid

&#x20;      .Color = 65535

&#x20;  End Witch

**End Sub**



El objetivo era:

1. **Seguir avanznado en la comprension de la estructura** **de la programacion**
2. **Perderle miedo a todas estas palabras y numeros**
3. **Aprender a simplificar para tener una programacion elegante que funciones con mas rapides y consumiendo menos recursos**





**--------------------------------------------------------**

**Contexto:**

Tenemos 2 macros:

* ResaltarMisFormulas → pinta de amarillo las celdas con fórmulas
* EliminarRelleno → quita el relleno de todas las celdas



El objetivo es usar F8 (depurador) para ejecutar línea por línea y descubrir cuáles líneas realmente hacen algo y cuáles son redundantes.



**Concepto — Estructura de puntos**

En VBA todo funciona como un árbol:

Selection.Interior.Color = 65535



|**Parte**|**Qué es**|
|-|-|
|Selection|Lo que esta seleccionado|
|.Interior|El interior de esa selección|
|.Color|El color de ese interior|
|= 65535|El valor que le asignamos (amarillo)|



**Concepto — WITH**

**With** evita repetir el objeto en cada línea:



|\*\*' Sin WITH — repetimos Selection.Interior 3 veces:<br />**Selection.Interior.Pattern = xlSolid<br />Selection.Interior.Color = 65535<br />Selection.Interior.TintAndShade = 0<br /><br />**' Con WITH — solo lo escribimos una vez:<br />\*\*With Selection.Interior<br />    .Pattern = xlSolid<br />    .Color = 65535<br />    .TintAndShade = 0<br />End With|
|-|





1. ###### **ResaltarMisFormulas**

**Código original:**

|**Sub** ResaltarMisFormulas()<br />    Selection.SpecialCells(xlCellTypeFormulas, 1).Select<br />    Selection.Interior.Pattern = xlSolid<br />    Selection.Interior.PatternColorIndex = xlAutomatic<br />    Selection.Interior.Color = 65535<br />    Selection.Interior.TintAndShade = 0<br />    Selection.Interior.PatternTintAndShade = 0<br />**End Sub**|
|-|



**Análisis línea por línea con F8:**

1. Selection.SpecialCells(xlCellTypeFormulas, 1).Select

✅ **Hace algo** → Selecciona todas las celdas que contienen fórmulas.



2\. Selection.Interior.Pattern = xlSolid

**✅ Hace algo →** Elimina las líneas internas entre celdas seleccionadas, establece patrón sólido.



3\. Selection.Interior.PatternColorIndex = xlAutomatic

**❌ No hace nada →** El color del patrón ya estaba en automático antes de ejecutar la macro → **se elimina.**



4\. Selection.Interior.Color = 65535

**✅ Hace algo →** Pinta de amarillo las celdas con fórmulas.



5\. Selection.Interior.TintAndShade = 0

**❌ No hace nada →** El tinte ya estaba en 0 → **se elimina.**



6\. Selection.Interior.PatternTintAndShade = 0

**❌ No hace nada** → Ya estaba en 0 → **se elimina.**



**Código final simplificado:**

|**Sub** ResaltarMisFormulas()<br />    Selection.SpecialCells(xlCellTypeFormulas, 1).**Select<br />**    **With** Selection.Interior<br />        .Pattern = xlSolid<br />        .Color = 65535<br />    **End With<br />End Sub**|
|-|









###### **2. EliminarRelleno**

**Código original:**

|**Sub** EliminarRelleno()<br />    Cells.**Select<br />**    **With** Selection.Interior<br />        .Pattern = xlNone<br />        .TintAndShade = 0<br />        .PatternTintAndShade = 0<br />    **End With<br />**    Range("A1:E1").**Select<br />End Sub**|
|-|



**Análisis línea por línea con F8:**



Cells.Select

**✅ Hace algo → Selecciona todas las celdas de la hoja.**



.Pattern = xlNone

**✅ Hace algo → Establece que el patrón de relleno sea ninguno → quita el relleno amarillo.**



.TintAndShade = 0

**❌ No hace nada →** El tinte ya estaba en 0 antes de ejecutar → **se elimina.**



.PatternTintAndShade = 0

**❌ No hace nada →** Ya estaba en 0 **→ se elimina.**



**Range("A1:E1").Select**

**✅ Hace algo** → Devuelve el cursor a A1:E1 al terminar.



**Código final simplificado:**

Como solo quedó **una línea** dentro del **With**, ya no tiene sentido mantenerlo:

|**Sub** EliminarRelleno()<br />    Cells.**Select<br />**    Selection.Interior.Pattern = xlNone<br />    Range("A1:E1").**Select<br />End Sub**|
|-|



###### **Resumen de líneas eliminadas**



|**Línea eliminada**|**Razón**|
|-|-|
|PatternColorIndex = xlAutomatic|Ya estaba en automático, no cambia nada|
|TintAndShade = 0|Ya estaba en 0, no cambia nada|
|PatternTintAndShade = 0|Ya estaba en 0, no cambia nada|
|With/End With en EliminarRelleno|Solo quedó 1 línea adentro, no tiene sentido mantenerlo|



**Regla de oro**

**|** Prueba, prueba y vuelve a probar con **F8** antes de eliminar cualquier línea.











































































###### **239. Simplificar el Código (Parte II)**



**Contexto**

Continuación de la lección anterior. Ahora se simplifica **EliminarRelleno** todavía más, de 3 líneas ejecutables a 2.



**Código de partida (3 líneas):**



|**Sub** EliminarRelleno()<br />    Cells.**Select<br />**    Selection.Interior.Pattern = xlNone<br />    Range("A1:E1").Select<br />**End Sub**|
|-|



**Análisis — ¿Qué es redundante?**

Las primeras dos líneas hacen esto:



|Cells.**Select**                          ' 1. Selecciona todas las celdas<br />Selection.Interior.Pattern = xlNone  ' 2. A esa selección le quita el relleno|
|-|



El problema es que **Cells ya implica todas las celdas** — no hace falta seleccionarlas primero para luego actuar sobre la selección. Se pueden unir en una sola línea:



|Cells.Interior.Pattern = xlNone<br />' Llama a todas las celdas Y les quita el relleno en un solo paso|
|-|



**Por qué Range("A1:E1") y no Range("A1")**

Porque la primera celda está **combinada** — abarca desde A1 hasta E1. Excel necesita el rango completo para seleccionarla correctamente.





**Código final (2 líneas ejecutables):**

|Sub EliminarRelleno()<br />    'Esta línea elimina el relleno de todas las celdas<br />    Cells.Interior.Pattern = xlNone<br /><br />    'Esta línea selecciona la primera celda<br />    Range("A1:E1").Select<br />End Sub|
|-|





**Comparación final de evolución del código**

|**Versión**|**Líneas ejecutables**|**Velocidad relativa**|
|-|-|-|
|Original (grabada por Excel)|7|1x|
|Después de lección 238|3|2x|
|Después de lección 239|2|3|



**Regla clave**

**| Los comentarios (') no afectan la velocidad porque el depurador los saltea. Úsalos libremente para documentar sin costo de rendimiento.**





**------**

Sobre: "El problema es que **Cells** ya implica todas las celdas — no hace falta seleccionarlas primero para luego actuar sobre la selección. Se pueden unir en una sola línea:"



**Forma larga — 2 pasos:**

|Cells.Select                         ' Paso 1: "Selecciona todo"<br />Selection.Interior.Pattern = xlNone  ' Paso 2: "A lo seleccionado, quítale el relleno"|
|-|



**Es como decir:**

| "Agarra todas las celdas... ahora a lo que agarraste, quítale el relleno"





**Forma corta — 1 paso:**

|Cells.Interior.Pattern = xlNone  ' "A todas las celdas, quítales el relleno"|
|-|



**Es como decir directamente:**

| "A todas las celdas, quítales el relleno"





El paso intermedio de **seleccionar** era innecesario porque **Cells** ya sabe que son todas las celdas. No necesitas seleccionarlas primero para poder actuar sobre ellas.











































































###### **240. Combinar e Invocar Macros en Excel**



**Contexto**

Tenemos 2 macros ya creadas y simplificadas:



* **ResaltarMisFormulas →** pinta de amarillo celdas con fórmulas
* **EliminarRelleno →** quita el relleno de todas las celdas



El objetivo es aprender 2 formas de ejecutar ambas macros en secuencia.



**------------**

###### **Forma 1 — Combinar: copiar el código dentro de una macro**

**Antes:**

|Sub ResaltarMisFormulas()<br />    Selection.SpecialCells(xlCellTypeFormulas, 1).Select<br />    With Selection.Interior<br />        .Pattern = xlSolid<br />        .Color = 65535<br />    End With<br />End Sub<br /><br />Sub EliminarRelleno()<br />    'Esta línea elimina el relleno de todas las celdas<br />    Cells.Interior.Pattern = xlNone<br />    'Esta línea selecciona la primera celda<br />    Range("A1:E1").Select<br />End Sub|
|-|





**Después — código de EliminarRelleno pegado dentro de ResaltarMisFormulas:**

|Sub ResaltarMisFormulas()<br />    'Esta línea elimina el relleno de todas las celdas<br />    Cells.Interior.Pattern = xlNone<br />    'Esta línea selecciona la primera celda<br />    Range("A1:E1").Select<br /><br />    Selection.SpecialCells(xlCellTypeFormulas, 1).Select<br />    With Selection.Interior<br />        .Pattern = xlSolid<br />        .Color = 65535<br />    End With<br />End Sub|
|-|



**Resultado:** Una sola macro que primero limpia el relleno y luego pinta las fórmulas de amarillo.









###### **Forma 2 — Invocar: crear una macro que llame a otras**

En lugar de copiar el código, se crea una nueva macro que llama a las otras dos por su nombre.



**Paso 1 — Escribir la nueva macro desde cero:**

|Sub InvocarAmbasMacros()<br /><br />End Sub|
|-|



Al escribir **Sub** + nombre + Enter, VBA agrega automáticamente el **End Sub.**



**Paso 2 — Usar CALL para invocar cada macro:**

|**Sub** InvocarAmbasMacros()<br />    **Call** EliminarRelleno<br />    **Call** ResaltarMisFormulas<br />**End Sub**|
|-|



**Truco para detectar errores de escritura:**

Escribir el nombre de la macro en **minúsculas**. Si VBA lo reconoce, automáticamente lo corrige a mayúsculas. Si no lo corrige → el nombre está mal escrito.



|call eliminarrelleno    → se convierte en → Call EliminarRelleno  ✅<br />call resaltarmisformulas → no se convierte                         ❌ (error de escritura)|
|-|











###### **Forma 2 simplificada - Sin CALL**

Call era obligatorio en versiones antiguas de VBA pero ya no es necesario. Funciona igual sin él:

|**Sub** InvocarAmbasMacros()<br />    EliminarRelleno<br />    ResaltarMisFormulas<br />**End Sub**|
|-|





###### **Flujo con F8 (depurador)**

|InvocarAmbasMacros arranca<br />        │<br />        ├── Call EliminarRelleno → salta a Sub EliminarRelleno()<br />        │         │<br />        │         └── ejecuta sus líneas → vuelve a InvocarAmbasMacros<br />        │<br />        └── Call ResaltarMisFormulas → salta a Sub ResaltarMisFormulas()<br />                  │<br />                  └── ejecuta sus líneas → vuelve a InvocarAmbasMacros → End Sub|
|-|





**Diferencia entre las 2 formas**

||**Forma 1 (Combinar)**|**Forma 2 (Invocar)**|
|-|-|-|
|Cómo funciona|Copia el código dentro de una macro|Llama a macros existentes por nombre|
|Mantenimiento|Si cambias algo, debes editar en un solo lugar|Si cambias algo, se refleja automáticamente|
|Recomendado|Para macros simples|Para macros reutilizables|

































































###### **241. Ocultar Macros en Excel**



|Sub InvocarAmbasMacros()<br />    EliminarRelleno<br />    ResaltarMisFormulas<br />End Sub<br /><br />**Private** Sub ResaltarMisFormulas()<br />    Selection.SpecialCells(xlCellTypeFormulas, 1).Select<br />    With Selection.Interior<br />        .Pattern = xlSolid<br />        .PatternColorIndex = xlAutomatic<br />        .Color = 65535<br />        .TintAndShade = 0<br />        .PatternTintAndShade = 0<br />    End With<br />End Sub<br /><br />**Private** Sub EliminarRelleno()<br />    'Esta línea elimina el relleno de todas las celdas<br />    Cells.Interior.Pattern = xlNone<br /><br />    'Esta línea selecciona la primera celda<br />    Range("A1:E1").Select<br />End Sub<br />|
|-|



**Concepto**

Usando **Private** antes de **Sub** se puede **ocultar una macro** del panel de macros, para que el usuario solo vea y ejecute las que tú elijas.



**Cómo aplicarlo**

Agregar **Private** antes de **Sub** en las macros que quieres ocultar:

|' ANTES:<br />Sub EliminarRelleno()<br /><br />' DESPUÉS:<br />Private Sub EliminarRelleno()|
|-|

|' ANTES:<br />Sub ResaltarMisFormulas()<br /><br />' DESPUÉS:<br />Private Sub ResaltarMisFormulas()|
|-|

|' Esta la dejamos visible (sin Private):<br />Sub InvocarAmbasMacros()|
|-|



**Resultado**

|**Macro**|**Visible en panel**|
|-|-|
|Private Sub EliminarRelleno|❌ Oculta|
|Private Sub ResaltarMisFormulas|❌ Oculta|
|Sub InvocarAmbasMacros|✅ Visible|



**Nota importante**

Las macros privadas **siguen funcionando** cuando son llamadas desde **InvocarAmbasMacros** — solo desaparecen del panel de macros visible al usuario.

























































###### **242. Por Que No Asignamos Atajos de Teclado a las Macros en Excel**



**Concepto**

Al crear una macro, Excel ofrece asignarle un atajo de teclado (**Ctrl + letra**). La recomendación es **no usarlos** por estas razones:





**Por qué NO asignar atajos**

**1 — Casi todas las letras ya están ocupadas:**



|**Atajo**|**Funcion**|
|-|-|
|Ctrol + A|Muestra el cuadro de diálogo Abrir|
|Ctrl+B|Muestra el cuadro de diálogo Buscar|
|Ctrl+C|Copia las celdas seleccionadas|
|Ctrl+D|Copia una fórmula hacia la derecha sobre el rango seleccionado|
|Ctrl+E|Selecciona todas las celdas de la hoja actual|
|Ctrl+G|Guarda el libro de trabajo|
|Ctrl+I|Muestra el cuadro de diálogo Ir a|
|Ctrl+J|Copia una fórmula hacia abajo sobre el rango seleccionado|
|Ctrl+K|Aplica formato de cursiva al texto seleccionado|
|Ctrl+L|Muestra el cuadro de diálogo Reemplazar|
|Ctrl+N|Aplica formato de negrita al texto seleccionado|
|Ctrl+P|Muestra el cuadro de diálogo Imprimir|
|Ctrl+R|Cierra el libro de trabajo|
|Ctrl+S|Subraya el texto seleccionado|
|Ctrl+T|Muestra el cuadro de diálogo Crear tabla|
|Ctrl+U|Nuevo libro de trabajo|
|Ctrl+V|Pega el contenido del portapapeles|
|Ctrl+X|Corta las celdas seleccionadas|
|Ctrl+Y|Rehace la última acción deshecha|
|Ctrl+Z|Deshace la última acción|
|Ctrl+1|Muestra el cuadro de diálogo Formato de celdas|
|Ctrl+2|Aplica formato de negrita al texto seleccionado|
|Ctrl+3|Aplica formato de cursiva al texto seleccionado|
|Ctrl+4|Subraya el texto seleccionado|
|Ctrl+5|Aplica el efecto de tachado al texto|
|Ctrl+6|Oculta o muestra los objetos de la hoja|
|Ctrl+8|Muestra los símbolos de esquema en la hoja|
|Ctrl+9|Oculta las filas seleccionadas|
|Ctrl+0|Oculta las columnas seleccionadas|









Solo quedan disponibles unas **10 letras** y el número **7**.



**2 — Sobreescribes funciones de Excel:**

Si asignas **Ctrl+P** a tu macro, ya no podrás imprimir con ese atajo — tu macro lo reemplaza.



**3 — No lo recordarás:**

Con decenas de macros creadas a lo largo del tiempo, es imposible recordar qué hacía **Ctrl+F** o **Ctrl+M**.





**Alternativa recomendada**

Asignar macros a **botones**, **imágenes u objetos** dentro de la hoja — es más visual, más intuitivo y no genera conflictos con los atajos nativos de Excel.























































###### **243. Por Qué Necesitamos Editar el Código de una Macro**



**Contexto**

Tenemos 4 hojas de ventas: Norte, Sur, Este, Oeste. Cada hoja tiene tiendas y una fila de totales. El problema es que no todas tienen la misma cantidad de tiendas:



|**Hoja**|**Tiendas**|**Fila Total**|
|-|-|-|
|Norte|10|Fila 16|
|Sur|10|Fila 16|
|Este|9|Fila 15|



**Macro grabada — HacerLineaSuperior**

**Código original grabado por Excel (13 líneas):**



|Sub HacerLineaSuperior()<br />    '<br />    ' HacerLineaSuperior Macro<br />    '<br />    Range("B16:M16").Select<br />    Selection.Borders(xlDiagonalDown).LineStyle = xlNone<br />    Selection.Borders(xlDiagonalUp).LineStyle = xlNone<br />    Selection.Borders(xlEdgeLeft).LineStyle = xlNone<br />    With Selection.Borders(xlEdgeTop)<br />        .LineStyle = xlDouble<br />        .ColorIndex = xlAutomatic<br />        .TintAndShade = 0<br />        .Weight = xlThick<br />    End With<br />    Selection.Borders(xlEdgeBottom).LineStyle = xlNone<br />    Selection.Borders(xlEdgeRight).LineStyle = xlNone<br />    Selection.Borders(xlInsideVertical).LineStyle = xlNone<br />    Selection.Borders(xlInsideHorizontal).LineStyle = xlNone<br />    Range("A1:E1").Select<br />End Sub|
|-|



**Análisis línea por línea con F8**



|**Linea**|**Hace algo**|**Razon**|
|-|-|-|
|Range("B16:M16").Select|✅|Selecciona fila de totales|
|xlDiagonalDown = xlNone|❌|No se tocó la diagonal|
|xlDiagonalUp = xlNone|❌|No se tocó la diagonal|
|xlEdgeLeft = xlNone|❌|No se tocó el borde izquierdo|
|xlEdgeTop = xlDouble|✅|Dibuja la línea doble superior|
|.ColorIndex = xlAutomatic|❌|Ya estaba en automático|
|.TintAndShade = 0|❌|Ya estaba en 0|
|.Weight = xlThick|❌|No cambia nada visible|
|xlEdgeBottom = xlNone|❌|No se tocó el borde inferior|
|xlEdgeRight = xlNone|❌|No se tocó el borde derecho|
|xlInsideVertical = xlNone|❌|No se tocó el interior vertical|
|xlInsideHorizontal = xlNone|❌|No se tocó el interior horizontal|
|Range("A1:E1").Select|✅|Devuelve cursor a celda inicial|





**Código simplificado (3 líneas):**

|**Sub** HacerLineaSuperior()<br />    ' Dibuja línea doble en el borde superior de las casillas de total<br />    Range("B16:M16").**Select<br />**    Selection.Borders(xlEdgeTop).LineStyle = xlDouble<br />    Range("A1:E1").**Select<br />End Sub**|
|-|



**El problema — Por qué necesitamos editar el código**

Al ejecutar la macro en la hoja **Este** (que tiene 9 tiendas en lugar de 10), la línea doble aparece en la fila incorrecta:



|Hoja Norte/Sur:  Total en fila 16  → macro dibuja en B16:M16  ✅<br />Hoja Este:       Total en fila 15  → macro dibuja en B16:M16  ❌ (fila equivocada)|
|-|



**Causa:** La macro usa **coordenadas fijas (B16:M16)** en lugar de **lógica dinámica** que detecte dónde está la fila de totales.





###### **Conclusión**

Grabar macros solo captura **coordenadas -** no razonamiento logico. Para que funciones en todas las hojas independientemente de cuantas tiendas tengan, hay que **editar el codigo manualmente** y reemplazar el rano fijo por una logica que detecte dinamicamente la fila de totales.





















































###### **244. ACTIVIDAD PRACTICA #1 - Simplificar el Codigo**

**Código original:**

|Sub DarFormatoATabla()<br />    Cells.Select<br />    With Selection.Interior<br />        .Pattern = xlNone<br />        .TintAndShade = 0<br />        .PatternTintAndShade = 0<br />    End With<br />    Selection.Font.Bold = False<br /><br />    Range("A1:J1").Select<br />    Selection.Font.Bold = True<br />    With Selection.Interior<br />        .Pattern = xlSolid<br />        .PatternColorIndex = xlAutomatic<br />        .Color = 49407<br />        .TintAndShade = 0<br />        .PatternTintAndShade = 0<br />    End With<br /><br />    Range("A1:J13").Select<br />    Selection.Borders(xlDiagonalDown).LineStyle = xlNone<br />    Selection.Borders(xlDiagonalUp).LineStyle = xlNone<br />    With Selection.Borders(xlEdgeLeft)<br />        .LineStyle = xlContinuous<br />        .ColorIndex = 0<br />        .TintAndShade = 0<br />        .Weight = xlThin<br />    End With<br />    With Selection.Borders(xlEdgeTop)<br />        .LineStyle = xlContinuous<br />        .ColorIndex = 0<br />        .TintAndShade = 0<br />        .Weight = xlThin<br />    End With<br />    With Selection.Borders(xlEdgeBottom)<br />        .LineStyle = xlContinuous<br />        .ColorIndex = 0<br />        .TintAndShade = 0<br />        .Weight = xlThin<br />    End With<br />    With Selection.Borders(xlEdgeRight)<br />        .LineStyle = xlContinuous<br />        .ColorIndex = 0<br />        .TintAndShade = 0<br />        .Weight = xlThin<br />    End With<br />    With Selection.Borders(xlInsideVertical)<br />        .LineStyle = xlContinuous<br />        .ColorIndex = 0<br />        .TintAndShade = 0<br />        .Weight = xlThin<br />    End With<br />    With Selection.Borders(xlInsideHorizontal)<br />        .LineStyle = xlContinuous<br />        .ColorIndex = 0<br />        .TintAndShade = 0<br />        .Weight = xlThin<br />    End With<br /><br />    Range("J2:J13").Select<br />    Selection.Font.Bold = True<br />End Sub|
|-|



**Análisis línea por línea**

**Bloque 1 — Limpiar formato:**



&#x20;   Cells.Select

&#x20;   With Selection.Interior

&#x20;       .Pattern = xlNone

&#x20;       .TintAndShade = 0

&#x20;       .PatternTintAndShade = 0

&#x20;   End With

&#x20;   Selection.Font.Bold = False



|**Linea**|**¿Sirve?**|**Qué hace / por qué se elimina**|
|-|-|-|
|**Cells.Select**|❌|Redundante - Se une con la siguiente linea|
|**.Pattern = xlNone**|✅|Quita el relleno de todas las celdas|
|**.TintAndShade = 0**|❌|Ya estaba en 0 - no cambia el tinte de color|
|**.PatternTintAndShade = 0**|❌|Ya estaba en 0 - no cambia el tinte del patron|
|**Selection.Font.Bold = False**|✅|Quita la negrita de todas las celdas|





&#x20;   Range("A1:J1").Select

&#x20;   Selection.Font.Bold = True

&#x20;   With Selection.Interior

&#x20;       .Pattern = xlSolid

&#x20;       .PatternColorIndex = xlAutomatic

&#x20;       .Color = 49407

&#x20;       .TintAndShade = 0

&#x20;       .PatternTintAndShade = 0

&#x20;   End With





**Bloque 2 — Encabezado:**

|**Linea**|**¿Sirve?**|**Qué hace / por qué se elimina**|
|-|-|-|
|Range("A1:J1").Select|❌|Redundante - se una con la siguiente linea|
|Selection.Font.Bold = True|✅|Pone en negrita el encabezado|
|.Pattern = xlSolid|✅|Establece relleno solido en el encabezado|
|.PatternColorIndex = xlAutomatic|❌|Ya estaba en automatico - no cambia el color del patron|
|.Color = 49407|✅|Pinta el encabezado de amarillo|
|.TintAndShade = 0|❌|Ya estaba en 0 - no cambia el tinte de color|
|.PatternTintAndShade =|❌|Ya estaba en 0 - no cambia el tinte del patron|





**Bloque 3 — Bordes:**



&#x20;   Range("A1:J13").Select

&#x20;   Selection.Borders(xlDiagonalDown).LineStyle = xlNone

&#x20;   Selection.Borders(xlDiagonalUp).LineStyle = xlNone

&#x20;   With Selection.Borders(xlEdgeLeft)

&#x20;       .LineStyle = xlContinuous

&#x20;       .ColorIndex = 0

&#x20;       .TintAndShade = 0

&#x20;       .Weight = xlThin

&#x20;   End With



|**Linea**|**¿Sirve?**|**Que hace / por que se elimina**|
|-|-|-|
|Range("A1:J13").Select|❌|Redundante - se une con las lineas siguientes|
|xlDiagonalDown = xlNone|❌|No se toco la diagonal - no elimina ningun borde|
|xlDiagonalUp = xlNone|❌|No se todo la diagonal - no elimina ningun borde|
|.LineStyle = xlContinuous|✅|Aplica linea continua en ese borde (x6 bordes)|
|.ColorIndex = 0|❌|Ya estaba en negro - no cambia el color del borde|
|.TintAndShade = 0|❌|Ya estaba en 0 - no cambia el tinte del borde|
|.Weight = xlThin|❌|Ya estaba en fino - no cambia el grosor del borde|







**Bloque 4 — Negrita columna Ganancia:**

todas las demas lineas son redundantes, entonces se simplifico a:



|**Linea**|**¿Sirve?**|**Que hace / por que se elimina**|
|-|-|-|
|Range("J2:J13").Select|❌|Redundante — se une con la siguiente línea|
|Selection.Font.Bold = True|✅|Pone en negrita la columna Ganancia|



###### 

###### 

###### **Código simplificado:**

|Sub DarFormatoATabla()<br /><br />    'Quita relleno y negrita de todas las celdas<br />    Cells.Interior.Pattern = xlNone<br />    Cells.Font.Bold = False<br /><br />    'Pone negrita y relleno amarillo en el encabezado<br />    Range("A1:J1").Font.Bold = True<br />    Range("A1:J1").Interior.Color = 49407<br /><br />    'Aplica bordes continuos a toda la tabla<br />    Range("A1:J13").Borders.LineStyle = xlContinuous<br /><br />    'Pone negrita en la columna Ganancia<br />    Range("J2:J13").Font.Bold = True<br /><br />End Sub|
|-|



**Comparación**

|**Version**|**Lineas ejecutables**|
|-|-|
|Original|\~35|
|Simplificada|6|



###### **Razon de por que no se incluyo:**

.Pattern = xlSolid    ✅    Establece relleno solido en el encabezado



R: En realidad **.Pattern = xlSolid no hace falta incluirlo** porque cuando pones **.Interior.Color = 49407** Excel automaticamente extablece el relleno solido - el color implica el patron solido.



Si lo quisieras incluir explícitamente quedaría así:

|Range("A1:J1").Interior.Pattern = xlSolid<br />Range("A1:J1").Interior.Color = 49407|
|-|



Pero es redundante porque .Color ya lo hace implícitamente. Por eso el código simplificado solo necesita:



|Range("A1:J1").Interior.Color = 49407|
|-|



