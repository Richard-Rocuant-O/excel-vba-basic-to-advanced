###### **194. Meta del Día 15: 30/03/2026**

1. **Hipervínculos**
2. **Macros (porciones de código que automatizan funciones en excel)**

###### 

###### 

###### 

###### 



###### **195. Hipervínculo a Otra Hoja del Libro**



**TEORIA: click aquí <-> links <-> destino**

**----**

**Insertar -> vinculo -> insertar vinculo** -> en nuestro caso queremos "Lugar de este documento"

Podemos modificar hipervínculo:

click detecho en el link -> **modificar hipervínculo**

**dentro de modificar hipervínculo:**

* Click en "info. en pantalla"-> información en pantalla: "ir a receta"

###### 

###### 

###### 

###### 

###### 



###### **196. Crea tu Primera Macro en Excel**

**¿Que es una macro?:**
Pequeño programa escrito con código dentro de excel que es capaz de ejecutar una serie de instrucciones en instantes o en otras palabras que puede automatizar una tarea

\---

Es necesario tener activada en excel la sección de **Programador.**

**¿Como se genera ese código?
1.** O bien lo podemos escribir directamente

2\. Podemos grabar una macro realizando esa accion para que esto se guarde en un código.



ir a Programador -> grabar macro -> ejecutar la accion en la hoja de excel (por ejemplo cambiar de hoja) -> detener macro



|Sub Macro1()<br />'<br />' Macro1 Macro<br />'<br /><br />'<br />    Sheets("RECETARIO").Select<br />End Sub<br />|
|-|



###### 





###### **197. Asignar Macro a un Botón en Excel**



Podemos crear nuestros propios botones en excel y a esos botones asignarles nuestros propios botones

###### **---**

Programador -> insertar -> botón (control de formulario)

insertar el botón en la hoja de "Sangucho de Tocino"

**nota:** un botón que no esta asociado con ninguna accion, no tienen ningún sentido en un software
Macros en: Este libro



**De nuevo, vamos a:**
Programador -> insertar -> botón (control de formulario) -> le asignamos la macro

la asociamos en una macro creada (tiene que ser en este libro)





..Para acoltar las hojas, para que el usuario tenga como una sencion mas de pagina web.
vamos a opciones -> avanzadas -> **Opciones de presentacion para este libro:** descheck en "Mostrar pestañas de hoja"



Se pueden asignar macros a cualquier objeto de excel.

###### 

###### 



###### **198. Guardar Macros en Excel**

###### 

Crear y trabajar con libros que contienen macros, requiere de extension especifica, que se llama .xlsm

###### 

###### 



###### **199. Crear Listas que Detecten Repeticiones**

###### 

Macro creada para automatizar eliminación de duplicados y ordenar alfabéticamente

|Sub LimpiarLista()<br />    'Seleccionar columna A<br />    Columns("A:A").Select<br />    <br />    'Eliminar Duplicados<br />    Application.CutCopyMode = False<br />    ActiveSheet.Range("$A$1:$A$1000").RemoveDuplicates Columns:=1, Header:=xlNo<br />    <br />    'Ordenar alfabericamente<br />    <br />    ActiveWorkbook.Worksheets("Ingredientes").Sort.SortFields.Clear<br />    ActiveWorkbook.Worksheets("Ingredientes").Sort.SortFields.Add2 Key:=Range( \_<br />        "A1:A1000"), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:= \_<br />        xlSortNormal<br />    With ActiveWorkbook.Worksheets("Ingredientes").Sort<br />        .SetRange Range("A1:A1000")<br />        .Header = xlNo<br />        .MatchCase = False<br />        .Orientation = xlTopToBottom<br />        .SortMethod = xlPinYin<br />        .Apply<br />    End With<br />    <br />    'Seleccionar Celda A1<br />    <br />    Range("A1").Select<br />End Sub|
|-|











###### 

###### 

###### 

###### 

###### 

###### 







###### 


**200. Identificar Elementos Faltantes**
---

###### 

**=DESREF(Ingredientes!$A$1;0;0;Contara(Ingredientes!$A;$A);1)**



**Paso 1- Excel evalúa primero lo que esta dentro: CONTARA**

CONTARA(Ingredientes!$A:$A)



Cuenta cuantas celdas con datos hay en toda la columna A de la hoja ingredientes. ->

Resultado: 25 (tienes 25 ingredientes)

###### 

**Paso 2 - Excel sustituye el resultado en DESREF**

=DESREF(Ingredientes!$A$1; 0; 0; 25; 1)

###### 

###### 

|#|**Argumento**|**Valor**|**Accion**|
|-|-|-|-|
|1|Referencia|Ingredientes!$A$1|Arranca en celda A1|
|2|filas|0|No se mueve hacia abajo|
|3|Columnas|0|No se mueve hacia la derecha|
|4 |Alto|25|El rango abarca 25 filas|
|5|Ancho|1|El rango tiene 1 columna|





**Paso 4 — Resultado final**

Excel construye el rango

Ingredientes!$A$1:$A$25



**Paso 5 — Lo dinámico**

Si mañana agregas un ingrediente mas -> **CONTARA** devuelve **26** -> el rango se convierte automáticamente en **$A$1:$A$26** sin tocar nada.





***PRIMER PASO 1: Definir recetas pendientes***

\---------------

=SI(ESBLANCO(A6);"";SI(ESNUMERO(COINCIDIR(A6;Ingredientes;0));"Cargado";"Pendiente"))



**TRUCO: control + click en cada hoja para que cuando demos a control + v, pegar la formula para que todo se copie**



**----**



***PRIMER PASO 2: Crear rango dinámico de ingredientes en la hoja del Recetario***

**Explicación:** Si descripción detecta que se añadió un ingrediente en sanguche de tocino, chile con carne y este ingrediente que se añadió no esta en la hoja de ingredientes, te saldría pendiente



=SI(ESNUMERO(COINCIDIR("Pendiente";'Sánguche de Tocino'!D6:D20;0));"Pendiente";"Cargado")



|**Paso 1 — Excel evalúa primero lo más interno: COINCIDIR<br />**COINCIDIR("Pendiente"; 'Sánguche de Tocino'!D6:D20; 0)<br /><br />Busca la palabra **"Pendiente"** dentro del rango D6:D20 de la hoja.<br />**-** Si la encuentra → devuelve un número (la posición, ej: 3)<br />- Si **no la encuentra** → devuelve error **#N/A<br /><br />Paso 2 — ESNUMERO evalúa el resultado de COINCIDIR<br />**ESNUMERO(3)       → TRUE   ✅  (encontró "Pendiente")<br />ESNUMERO(#N/A)    → FALSE  ❌  (no encontró "Pendiente")<br /><br />**Paso 3 — SI decide qué mostrar<br />**SI(TRUE;  "Pendiente"; "Cargado")  →  muestra "Pendiente"<br />SI(FALSE; "Pendiente"; "Cargado")  →  muestra "Cargado"<br />----<br />**Resumen visual<br />**¿Existe "Pendiente" en D6:D20?<br />        │<br />        ├── SÍ → muestra "Pendiente"<br />        │<br />        └── NO → muestra "Cargado"<br />----<br />**En palabras simples:<br />**si en alguna celda del rango D6:D20 hay algo pendiente, la fórmula te avisa. Si todo está cargado, te lo confirma.<br />|
|-|









###### 

###### 









###### 


**201. Crear Listas Desplegables en Excel**
---



Datos -> validación de datos -> foramto lista con referencia a la tabla dinámica de Ingredientes

Arrastrar a lo demás

###### 

















###### 


**202. Construir Cadenas Indirectas para Hojas de Excel**
---

**Lo que ya sabemos:**

Si ya sabemos indirecto, coincidir, concatenar

###### **----**

**¿Como esta construido el nombre de la hoja?**
'(nombre hoja)'!(rango)

###### 

##### **Primera parte: la formula base para referenciar una hoja**

**Construccionde un texto** que forma una referencia a una hoja.

**="'"\&$A5\&"'!A:A"**



Es una formula que **pega 3 pedazos de texto:**

"'"  \&  $A5  \&  "'!A:A"



|**Pedazo  1:** "'"<br />'<br /><br />**Pefazo 2: $A5<br />**Sánguche de Tocino<br /><br />**Pefazo 3: "'!A:A"<br />**'!A:A<br /><br />----<br />**Resultado final - todo pegado:<br />**'Sánguche de Tocino'!A:A<br /><br />----<br />Eso es todo. La formula no calcula nada, solo **construye ese texto** uniendo los 3 pedazos con \&|
|-|





**Este de aca es una hoja?**

**R:**

Sí. **'Sánguche de Tocino'!A:A** es exactamente la forma en que Excel hace referencia a **toda la columna A de la hoja "Sánguche de Tocino".**



La estructura es siempre:

'Nombre de la hoja'!Rango





**La estructura es siempre:**

'Nombre de la hoja'!Rango



|**Parte**|**Que es**|
|-|-|
|'Sánguche de Tocino'|Nombre de la hoja|
|!|separador|
|A:A|Columna A completa de esa hoja|



Entonces la fórmula ="'"\&$A5\&"'!A:A" está construyendo dinámicamente la dirección de una hoja según el nombre que haya en A5.







##### **Segunda parte: Envolver la formula dentro de Indirecto**

=COINCIDIR(F$4;INDIRECTO("'"\&$A5\&"'!A:A");0)



**Paso 1 — Excel evalúa primero lo más interno: la cadena de texto**

"'"\&$A5\&"'!A:A"



Construye el texto:

'Sánguche de Tocino'!A:A



**Paso 2 - INDIRTECTO convierte ese texto en una referencia real**

INDIRECTO('Sánguche de Tocino'!A:A)



Ahora Excel ya no ve un texto, sino **la columna A real** de la hoja Sánguche de Tocino.



**Paso 3 - COINCIDIR busca el ingrediente**

COINCIDIR(F$4; columna A de Sánguche de Tocino; 0)



Busca el valor de F4 (**Tocino)** dentro de esa columna

* Si lo **encuentra ->** devuelve su posición (ej: **6)**
* Si **no lo encuentra ->** devuelve **#N/D**



**Paso 4 - Por que los referencias tienen $ donde los tienen**

|**Referencia**|**$ en**|**Significa**|
|-|-|-|
|F$4|fila fija|Al copiar hacia abajo siempre busca la fila 4 (ingrediente)|
|$A5|columna fija|Al copiar hacia la derecha siempre toma la columna A (receta)|



**Resumen en una linea:**

Busca si el ingrediente de la fila 4 existe en la hoja de la receta que está en la columna A.



###### 
































**203. Modificar la Expresión del Resultado**
---

###### 

**1er arreglo:** Arreglar que si te aprace #N/D que no te aparezca nada.



###### **=SI(ESERROR(COINCIDIR(F$4;INDIRECTO("'"\&$A5\&"'!A:A");0));"NO";"SI")**



###### **Paso a paso**

###### **Paso 1 — Construye la referencia dinámica**

"'"\&$A5\&"'!A:A"   →   'Sánguche de Tocino'!A:A

###### 

###### **Paso 2 — INDIRECTO la convierte en referencia real**

INDIRECTO('Sánguche de Tocino'!A:A)   →   columna A real de esa hoja





###### **Paso 3 — COINCIDIR busca el ingrediente**

COINCIDIR(F$4; columna A de Sánguche de Tocino; 0)

* Encuentra Tocino → devuelve 6
* No encuentra Coliflor → devuelve #N/D



###### **Paso 4 — ESERROR evalúa el resultado**

ESERROR(6)     →   FALSE  (no es error, lo encontró)

ESERROR(#N/D)  →   TRUE   (es error, no lo encontró)



###### **Paso 5 — SI decide qué mostrar**

SI(FALSE; "NO"; "SI")  →  muestra "SI"   ✅ (ingrediente está en la receta)

SI(TRUE;  "NO"; "SI")  →  muestra "NO"   ❌ (ingrediente NO está en la receta)







###### **Resumen visual**

¿El ingrediente está en la receta?

&#x20;       │

&#x20;       ├── SÍ → muestra "SI"

&#x20;       │

&#x20;       └── NO → muestra "NO"



**Diferencia clave con la fórmula anterior** — antes usabas **ESNUMERO**, ahora usas **ESERROR**. El resultado es el mismo pero la lógica es invertida:



|**Formula** |**Cuando encuentra**|**Cuando no encuentra**|
|-|-|-|
|**ESNUMERO**|TRUE|FALSE|
|**ESERROR**|FALSE|TRUE|

























###### 


**204. Calcular el Resultado Final**
---

###### 

###### =CONTAR.SI(E5:K5;"SI")/CONTARA(INDIRECTO("'"\&A5\&"'!A6:A20"))

###### 

###### **Paso 1 — CONTAR.SI cuenta los "SI" de la fila**

CONTAR.SI(F5:J5;"SI")



Cuenta cuantas celdas dicen "SI" en el rango F5:J5.
En la fila 5 (Sánguche de Tocino) -> 5 SIs





###### **Paso 2 - Construye la referencia dinámica**

"'"\&A5\&"'!A6:A20"   →   'Sánguche de Tocino'!A6:A20





###### **Paso 3 — INDIRECTO la convierte en referencia real**

INDIRECTO('Sánguche de Tocino'!A6:A20)   →   rango real A6:A20 de esa hoja





###### **Paso 4 — CONTARA cuenta los ingredientes de esa receta**

CONTARA(A6:A20 de Sánguche de Tocino)   →   5 ingredientes



###### 

###### **Paso 5 — La división calcula el porcentaje**

5 / 5   →   1   →   100%





###### **Resumen visual**

|¿Cuántos ingredientes tienes disponibles?<br />─────────────────────────────────────────<br />    SIs en la fila<br />   ────────────────  =  % de ingredientes disponibles<br />   Total ingredientes<br />        de la receta|
|-|



Sánguche de Tocino tiene 5 ingredientes y los 5 están disponibles → 100%

Chile con Carne no tiene ninguno disponible → 0%



**----**

Perfecto, eso es **formato condicional con conjunto de iconos.** Las reglas que ves son:

|**Icono**|**Condición**|**Significa**|
|-|-|-|
|**✅ Verde**|>= 1|100% de ingredientes disponibles|
|⚠️ Amarillo|> 0 y < 1|Tiene algunos ingredientes (ej: 14%, 17%)|
|❌ Rojo|<= 0|0% de ingredientes disponibles|





**Cómo aplicarlo**

1. Selecciona el rango **D5:D11** (columna % Posible)

2\. **Inicio** → **Formato condicional → Nueva regla**

3\. Selecciona **"Aplicar formato a todas las celdas según sus valores"**

4\. En **Estilo de formato** elige **Conjuntos de iconos**

5\. En **Estilo de icono elige el set** ✅⚠️❌

6\. Configura así:



✅  cuando valor  >=  1   Tipo: Número

⚠️  cuando valor  >   0   Tipo: Número

❌  cuando valor  <= 0



7\. Marca **"Mostrar icono únicamente"** si quieres ocultar el número y ver solo el icono

8\. Aceptar















































###### **205. Proyecto del Día 15**



**Paso 1 — Listas desplegables en fila 6**

**C6 — Color de Pelo:**



1. Click en celda **C6**
2. Pestaña **Datos → Validación de datos**
3. Permitir: **Lista**
4. En Origen escribir:

=Datos!$A$1:$A$5

**Aceptar**



**D6 — Tipo de Pelo:**

Click en celda **D6**

Pestaña **Datos → Validación de datos**

Permitir: **Lista**

En Origen escribir:

=Datos!$C$1:$C$4

**Aceptar**



**E6 — Color de Ojos:**

Click en celda **E6**

Pestaña **Datos → Validación de datos**

Permitir: **Lista**

En Origen escribir:

=Datos!$E$1:$E$3

**Aceptar**



**------------------**

**Paso 2 — Fórmulas SI/NO**



**C7 — Color de Pelo de Pedro:**

1. Click en celda **C7**
2. Escribir:

=SI(ESERROR(COINCIDIR(C$6;INDIRECTO("'"\&$B7\&"'!B3");0));"NO";"SI")



**D7 — Tipo de Pelo de Pedro:**

Click en celda D7

Escribir:

=SI(ESERROR(COINCIDIR(D$6;INDIRECTO("'"\&$B7\&"'!B4");0));"NO";"SI")



**E7 — Color de Ojos de Pedro:**

Click en celda E7

Escribir:

=SI(ESERROR(COINCIDIR(E$6;INDIRECTO("'"\&$B7\&"'!B5");0));"NO";"SI")



**Copiar a todas las personas (filas 8 a 15):**

1. **Seleccionar C7:E7**
2. **Ctrl+C**
3. **Seleccionar C8:E15**
4. **Ctrl+V**



**----**

**Paso 3 — Fórmula de Coincidencia en columna F**

**F7 — Porcentaje de Pedro:**



Click en celda **F7**

Escribir:

=CONTAR.SI(C7:E7;"SI")/3



**Formatear como porcentaje:**

Click en **F7**

Pestaña **Inicio** → grupo **Número** → click en %





**Copiar a todas las personas:**

1. Click en **F7**
2. **Ctrl+C**
3. Seleccionar **F8:F15**
4. **Ctrl+V**





\----

**Paso final (opcional)**
1. Hipervínculos con nombres























