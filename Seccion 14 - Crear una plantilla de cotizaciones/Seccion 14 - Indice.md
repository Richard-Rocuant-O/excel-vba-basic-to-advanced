###### **181. 21/3: Meta del Día 14:**

1. **Nombres de rango**

**2. Rangos con nombre pueden clasificarse en dos grupos principales:**

**2.1 Estaticos**

**2.2 Dinamicos**







###### **182. Nombre de Rango Estático 1/2 - Una Celda: Archivo (182. Nombre de Rango Estático - Una Celda)**

**Rango estatico:** Hace referencia a una celda especifica

=F8\*$D$5
En vez de usar como referencia una **coordenada.**

**Podemos ponerle un nombre a la celda**

=F8\*Ganancia -> nombre de rango estatico para una sola celda



=BUSCARV(producto\_buscado;tabla;2;FALSO)









###### **183. Nombre de Rango - Múltiples Celdas 2/2: Archivo (183. Nombre de Rango - Múltiples Celdas)**

**Intrucciones dentro del excel**

**1. Renombrar toda la tabla como "Tabla"**

**2. Nueva formula refiriendose a solo Tabla**



=BUSCARV(C14;tabla;2;FALSO)

Aunque lo desplazemos hacia abajo siempe referencia a tabla













###### **184. Etiquetas de Filas - Múltiples Celdas: Archivo (184. Etiquetas de Filas - Múltiples Celdas)**

**Truco** para aprender a crear nombres de rangos mucho mas rápida, de manera automática

**Formulas**➡️**Crear desde la selección**

**Formulas**➡️**Administrador de nombres**



















###### **185. Etiquetas de Filas y Columnas: Archivo(185. Etiquetas de Filas y Columnas)**

**1ra Utilidad:**

Aprederemos como crear estos rangos pero esta vez tanto de manera horizontal como vertical a partir de encabezados de filas y columnas

**Formulas**➡️**Crear desde la selecciono**➡️**Check en Fila superior** y **Check en Columna izquierda**

Con esto logramos que todas las columnas obtengan el nombre de sus encabezados y lo mismo para las filas



=SUMA(Total)

=SUMA(Ingresos)



**2da Utilidad:**

=Armario Ingresos

=Ingresos Escritorio























###### **186. Etiquetas en Fórmulas: 186. archivo (Etiquetas en Fórmulas)**

Aprenderemos a usar la función **indirecto**

**=B10 B12**



**1er ej:** =INDIRECTO(I5)

**2do ej:** =INDIRECTO(H7\&I7)

**3er ej:** =INDIRECTO(M7\&N7+O7)



Ahora en vez de usar: =B10 B12

**=INDIRECTO(B10) INDIRECTO(B12)**



Asi es como usamos **indirecto** para hacer referencia nombres de celda que son **etiquetas**



**------**

|**INDIRECTO (186) → convierte un texto en una referencia real.<br /><br />**=INDIRECTO("B10")    → va a la celda B10<br />=INDIRECTO(I5)       → va a la celda cuyo nombre está escrito en I5<br />=INDIRECTO(H7\&I7)    → une dos textos y los convierte en referencia<br /><br />¿Para qué sirve INDIRECTO?<br />Para hacer referencias dinámicas — que cambien según lo que el usuario escriba, sin tocar la fórmula. Si I5 dice "Ventas", =INDIRECTO(I5) va a donde apunte ese nombre, y si cambiás I5 a "Costos", la fórmula apunta sola a otro lugar.|
|-|



**Nota:** logra referenciarlo porque la celda se llama B10 y la otra B12















###### **187. Nombres de Rango Dinámicos:**

Para que cuando queremos agregar nuevas columnas, cuando creamos la nueva función no se actualiza, y hay que estar constantemenr actualizando de manera manual la referencia.

**La minitabla no actualiza su rango al momento de agregar una nueva columna o fila.**



Lo que hacemos es hacer uso de contara

**NUEVO:** después hacemos uso de **desref**

Lo que hace **desref** es que a partir de una celda (que seria la celda de referencia) es desplazarse hacia abajo tantas filas como le indiques, hacia la derecha tantas columnas como le indiques y devolverte el valor que ha encontrado una vez que ha hecho ese movimiento

**=DESREF(L9;2;3)**



Hasta el momento, hemos creado nombres a partir del cuadro de nombres, pero esto solamente sirve para crear nombres estáticos. para crear nombres de rangos dinámicos si o si debemos ir a un botón de **Formulas**➡️**Administrador de nombres** ➡️buscamos el que dice "minitabla" y anotamos esta formula:

**=DESREF(Hoja3!$B$2;0;0;CONTARA(Hoja3!$B:$B);CONTARA(Hoja3!$2:$2))**





**=BUSCARV($G13;minitabla;2;FALSO)**

**=BUSCARV($G13;minitabla;3;FALSO)**



Ahora cada vez que se agregue una columna o fila nueva. la referencia de minitabla se actualizara gracias a la formula



|**La fórmula construye un rango dinámico. De adentro hacia afuera:<br />DESREF tiene 5 argumentos:<br />**=DESREF(celda\_inicio; filas; columnas; alto; ancho)<br />-----<br />**Aplicado a tu fórmula:<br />**=DESREF(Hoja3!$B$2; 0; 0; CONTARA(Hoja3!$B:$B); CONTARA(Hoja3!$2:$2))<br />-----<br />**Aplicado a tu fórmula:<br />**=DESREF(Hoja3!$B$2; 0; 0; CONTARA(Hoja3!$B:$B); CONTARA(Hoja3!$2:$2))<br />- Hoja3!$B$2 → celda de inicio (esquina superior izquierda de la tabla)<br />- 0; 0 → no te muevas, quedáte en B2<br />- CONTARA($B:$B) → contá cuántas filas tiene la tabla (alto dinámico)<br />- CONTARA($2:$2) → contá cuántas columnas tiene la tabla (ancho dinámico)<br />-----<br />\*\*El truco está en CONTARA:<br />\*\*En vez de decirle "el rango es de 5 filas y 3 columnas" de forma fija, le decís "contá cuántas celdas ocupadas hay" — entonces cuando agregás una fila o columna nueva, CONTARA devuelve un número mayor y el rango se expande solo automáticamente.<br />-----<br />**Resultado: minitabla** siempre apunta a toda la tabla, sin importar cuántas filas o columnas tenga en ese momento.|
|-|

















###### **188. Nombres de Rango Dinámicos en Títulos: Archivo (188. Nombres de Rango Dinámicos en Títulos)**

**Usamos primero ese:**

=desref(Hoja4!$A$1;0;0;contara(Hoja4!$A:$A);contara(Hoja4!$1:$1))



**2. Pero si pongo producto me va a filtrar la columna**

Entonces la desviamos:

=desref(Hoja4!$A$1;1;0;contara(Hoja4!$A:$A)-1;contara(Hoja4!$1:$1))



|De adentro hacia afuera:<br />=DESREF(Hoja4!$A$1; 1; 0; CONTARA(Hoja4!$A:$A)-1; CONTARA(Hoja4!$1:$1))<br />- **$A$1** → empieza en la celda A1 (el encabezado "Producto")<br />- **1; 0** → bajá 1 fila (para saltear el encabezado), no te muevas de columna<br />- **CONTARA($A:$A)-1** → contá filas ocupadas en columna A, restá 1 para no contar el encabezado → alto dinámico<br />- **CONTARA($1:$1) →** contá columnas ocupadas en fila 1 → ancho dinámico<br />|
|-|



**Diferencia clave con la fórmula anterior:**

||**Formula Anterior**|**Esta formula**|
|-|-|-|
|inicio|B2 (primer dato)|A1 (encabezado)|
|Salto|0 (no salta)|1 (salta el encabezado)|
|Alto|CONTARA directo|CONTARA -1|



Acá el rango arranca en A1 donde está el encabezado, entonces hay que bajar 1 fila para empezar en los datos reales, y restar 1 al CONTARA para no contar el encabezado en el alto del rango.



**Resultado: minitabla** apunta solo a los datos (sin encabezado), y se expande automáticamente al agregar filas o columnas.























###### **189. Gráficos Dinámicos: Archivo (189. Gráficos Dinámicos)**

###### **Lo ya sabido**

1. Creamos un grafico X

**2.** Le damos nombre a las celdas. Que uno se llame Fecha y otro Ganancia

**3. Para Fecha:** =DESREF(Hoja1!$A$3;1;0;6;1)

**4. Para Ganancia:** =DESREF(Hoja1!$B$3;1;0;6;1)



###### **Lo nuevo**

=**Para Fecha:** DESREF(Hoja1!$A$3;Hoja1!$A$1;0;6;1)

=**Para Ganancia:** DESREF(Hoja1!$B$3;Hoja1!$A$1;0;6;1)

Ahora cada vez que cambiamos A1 se cambia el rango de la celda (en que fila empezar)





después vamos a **Programador**➡️**Insertar**➡️**Bara de desplazamiento (control ActiveX) (para poder reemplazar esa celda A1 a algo visualmente mas intuitivo)**



Después click derecho en el scroll➡️Propiedades➡️

En linkedCell: Hoja1!a1

Salimos en modo de diseño



Ahora modificamos para que el scroll **tenga un limite:**

Min: 1

Max: 23



¿Por que 23?

porque empezamos en 6 filas. y tenemos en total 29

29-6 = 23 posibilidades de movimiento





\----

Ahora haremos que cambie el **Titulo del grafico**

**En la Celda C1 Escribimos:** =INDIRECTO("A"\&A1+3)

|La formula contruye dinámicamente el nombre de una celda y va a buscar su valor.<br />**Paso a paso:<br />**- **A1** contiene el número del scroll (1, 4, 9, etc.)<br />- **A1+3** → le suma 3 para compensar que los datos empiezan en fila 4 (fila 3 es encabezado + 1 de offset)<br />- **"A"\&A1+3 →** concatena la letra "A" con ese número → genera un texto como "A4", "A7", "A12"<br />- **INDIRECTO(...) →** convierte ese texto en una referencia real y devuelve el valor de esa celda<br /><br />\*\*Ejemplo concreto:<br />**A1 = 1  →  "A" \& 1+3  =  "A4"  →  INDIRECTO("A4")  →  25-02-2015<br />A1 = 4  →  "A" \& 4+3  =  "A7"  →  INDIRECTO("A7")  →  28-02-2015<br />A1 = 9  →  "A" \& 9+3  =  "A12" →  INDIRECTO("A12") →  05-03-2015<br /><br />**¿Por qué +3?<br />\*\*Porque la columna A tiene encabezados en filas 1, 2 y 3 ("Fecha" está en A3). Los datos reales empiezan en A4. Entonces cuando el scroll vale 1, querés ir a A4, no a A1. El +3 es el ajuste para saltar esos encabezados.<br />|
|-|

**Este es el DESDE**



\----

Ahora para poner la fecha final

**=INDIRECTO("A"\&A1+9)**

|\*\*=INDIRECTO("A"\&A1+9)<br />\*\*Toma el valor del scroll en A1, le suma 9 (para compensar el offset de filas), concatena la letra "A" con ese número generando un texto como `"A10"`, y INDIRECTO convierte ese texto en una referencia real devolviendo el valor de esa celda.<br /><br />**Ejemplo:<br />**`<br />A1 = 1  →  "A" \\\\\\\& 1+9  =  "A10"  →  devuelve el valor de A10<br />A1 = 4  →  "A" \\\\\\\& 4+9  =  "A13"  →  devuelve el valor de A13<br />`<br /><br />La única diferencia con `=INDIRECTO("A"\\\\\\\&A1+3)` es el offset — acá sumás 9 en vez de 3, lo que significa que apuntás 6 filas más abajo en la tabla (el ancho del gráfico).|
|-|



**Este es el HASTA**



**----**

**FINALMENTE:**

**Agregamos:** ="Desde el "\&TEXTO(C1;"dd/mm/yy")\&" hasta el "\&TEXTO(D1;"dd/mm/yy")

|**¿Qué hace?<br />Construye un texto dinámico concatenando partes fijas con fechas formateadas.<br />- "Desde el " →** texto fijo<br />**- TEXTO(C1;"dd/mm/yy") →** convierte la fecha de C1 a texto con formato legible<br />**- " hasta el " →** texto fijo<br />**- TEXTO(D1;"dd/mm/yy") →** convierte la fecha de D1 a texto<br /><br />\*\*Resultado ejemplo:<br />**Desde el 05/03/15 hasta el 10/03/15<br /><br />**¿Por qué TEXTO()?<br />\*\*Porque si concatenás una fecha directamente con \& sin TEXTO, Excel devuelve el número interno de la fecha (ej: 42068) en vez del formato legible. TEXTO fuerza el formato visual que querés mostrar.<br />|
|-|













































###### **190. IMPORTANTE: Nombres de Rango Dinámicos Horizontales para Gráficos**

**2 estrategias para este tipo de rango:**

* \*\*Fija (\*\*Graficar siempre la misma cantidad de elemtnos pero desplazandose siempre hacia los ultimos registros)
* \*\*Creciente (\*\*Siempre graficar la totalidad de los datos, ampliandose si se añaden registros a la tabla)



Explicadas en png:

1. **190 Grafijo fijo - cada vez que se añade. el la referencia va ir siendo fija.png**
2. **190. Grafico creciente - cada vez que agregar nuevos registros, el grafico va a ir incrementando.png (los ULTIMOS 5 registros y excluye los demas y excluye los 2 ultimos)**





**-----------**

**Recordatorio de los parametros de =DESREF(celda\_inicio; filas; columnas; alto; ancho)**

|**Parámetro**|**Qué hace**|
|-|-|
|celda\_inicio|Desde dónde empieza — la celda de referencia|
|filas|Cuántas filas bajar desde la celda inicio (0 = no bajar)|
|columnas|Cuántas columnas moverse a la derecha (0 = no moverse)|
|alto|Cuántas filas de alto tiene el rango devuelto|
|ancho|Cuántas columnas de ancho tiene el rango devuelto|



**Ejemplo simple:**

=DESREF(A1; 2; 3; 1; 1)

Empezá en A1

Bajá 2 filas → llegás a fila 3

Movete 3 columnas → llegás a columna D

Devolvé 1 fila de alto y 1 de ancho

Resultado: el valor de la celda D3



\-----------

###### **Ejemplo Visual de ALTO Y ANCHO DE DESREF**

**Ejemplo 1**

Imaginá esta tabla:

&#x20;    A        B        C

1   Lunes    Martes   Miércoles

2    10        20       30

3    40        50       60

4    70        80       90



**Sin alto y ancho → devuelve 1 celda:**

*=DESREF(A1; 1; 1; 1; 1)*



* Empezá en A1
* Bajá 1 fila, movete 1 columna → llegás a B2
* Alto 1, ancho 1 → 1 sola celda
* Resultado: 20



**Ejemplo 2**

**Con alto y ancho** → devuelve un bloque:

*=DESREF(A1; 1; 0; 3; 2)*



* Empezá en A1
* Bajá 1 fila, no te muevas → llegás a A2
* Alto 3, ancho 2 → bloque de 3 filas x 2 columnas
* Resultado: el rango A2:B4



&#x20;    A        B

2   10        20

3   40        50

4   70        80

**Clave:** alto y ancho definen cuánto "expande" la selección desde el punto de llegada.







\-----

###### **Lo nuevo**

=DESREF(Creciente!$B$1; 0; 0; 1; CONTARA(Creciente!$1:$1))



|- **$B$1 →** empezá en B1 (primera fecha)<br />- **0; 0** → no te muevas, quedáte en B1<br />- **1** → el bloque tiene 1 fila de alto (solo la fila de fechas)<br />**- CONTARA($1:$1)** → el bloque tiene X columnas de ancho — las que haya ocupadas en la fila 1<br /><br />\*\*Visualmente<br /><br />\*\*B        C        D        E        F<br />1  05-may \| 06-may \| 07-may \| 08-may \| 09-may<br />CONTARA cuenta 5 fechas → ancho = 5 → el rango devuelto es \*\*B1:F1<br /><br />\*\*CONTARA cuenta 5 fechas → ancho = 5 → el rango devuelto es \*\*B1:F1<br />\*\*Si agregás 10-may en G1 → CONTARA cuenta 6 → el rango se expande solo a **B1:G1** ✅|
|-|



##### **¿Que hace CONTARA(Creciente!$1:$1))?**



**Tabla original (5 fechas):**



A        B        C        D        E        F

1            05-may   06-may   07-may   08-may   09-may

2   Mesa       9        5        6        8        11

3   Silla      15       22       15       11       25

4   Armario    3        4        1        8        6

Gráfico muestra **5 barras ✅**



**Agregás 10-may:**



A        B        C        D        E        F        G

1            05-may   06-may   07-may   08-may   09-may   10-may  ← nueva

2   Mesa       9        5        6        8        11       7

3   Silla      15       22       15       11       25       20

4   Armario    3        4        1        8        6        2



**Sin creciente (rango fijo):**

Gráfico sigue mostrando solo B1:F1

05-may | 06-may | 07-may | 08-may | 09-may   ← 10-may NO aparece ❌





**Con creciente (rango dinámico):**

CONTARA detecta 6 columnas → rango se expande a B1:G1

05-may | 06-may | 07-may | 08-may | 09-may | 10-may  ← aparece sola ✅



**-----------------**

|=DESREF(Creciente!$A$4;0;1;1;CONTARA(Creciente!$4:$4)-1)<br />=DESREF(Creciente!$B$1;0;0;1;CONTARA(Creciente!$1:$1))<br />=DESREF(Creciente!$A$2;0;1;1;CONTARA(Creciente!$2:$2)-1)<br />=DESREF(Creciente!$A$3;0;1;1;CONTARA(Creciente!$3:$3)-1)<br /><br />Las 4 fórmulas siguen la misma lógica — una por cada fila de la tabla:<br />**creciente\_fecha (fila 1):<br />**=DESREF(Creciente!$B$1;0;0;1;CONTARA(Creciente!$1:$1))<br />- Empieza en **B1** (primera fecha)<br />- No se mueve<br />- Alto 1, ancho dinámico sin restar 1 porque la fila 1 no tiene encabezado en columna A<br /><br />**creciente\_mesa (fila 2):<br />**=DESREF(Creciente!$A$2;0;1;1;CONTARA(Creciente!$2:$2)-1)<br />- Empieza en A2 (donde dice "Mesa")<br />- Se mueve 1 columna → llega a B2 (salta "Mesa")<br />- CONTARA -1 para no contar "Mesa"<br /><br />**creciente\_silla (fila 3):<br />**=DESREF(Creciente!$A$3;0;1;1;CONTARA(Creciente!$3:$3)-1)<br />- Igual que Mesa pero en fila 3 (salta "Silla")<br /><br />**creciente\_armario (fila 4):<br />**=DESREF(Creciente!$A$4;0;1;1;CONTARA(Creciente!$4:$4)-1)<br />- Igual que Mesa pero en fila 4 (salta "Armario")<br />|
|-|



**Patrón general para Mesa/Silla/Armario:**

|**Argumento**|**Valor**|**Por que**|
|-|-|-|
|inicio|$A$fila|Empieza en col A donde está el nombre|
|Filas|0|No baja|
|Columnas|1|Salta el nombre del producto|
|Alto|1|Una sola fila|
|Ancho|CONTARA-1|Resta el encabezado|





###### **EJE HORIZONTAL PARA VALORES DINAMICOS (USO DE CRECIENTE)**

**--------Para el eje horizontal ➡️Seleccionar datos...➡️En: "Etiquetas del eje horizontal (categoria) click en Editar➡️ahi aparece:
En rango de rotulos del eje ='190. Nombres de Rango Dinámicos Horizontales para Gráficos.xlsm'!creciente\_fecha**



###### **--------Para el eje horizontal➡️Seleccionar datos...➡️En: Entradas de leyenda (Series)➡️Click en "Modificar"➡️EN CADA UNO DE ELLOS**

**por ejemplo en mesa:**



**Nombre de la serie:** =Creciente!$A$2

**Valores de la serie:** ='190. Nombres de Rango Dinámicos Horizontales para Gráficos.xlsm'!creciente\_mesa



**por ejemplo en Silla:**

=Creciente!$A$3

='190. Nombres de Rango Dinámicos Horizontales para Gráficos.xlsm'!creciente\_silla





**por ejemplo en Armario:**

=Creciente!$A$4

='190. Nombres de Rango Dinámicos Horizontales para Gráficos.xlsm'!creciente\_armario











\------

###### **AHORA EN LA HOJA DE FIJO: Archivo (190. Nombres de Rango Dinámicos Horizontales para Gráficos)**

**fijo armario:** =DESREF(Fijo!$A$4;0;CONTARA(Fijo!$4:$4)-5;1;5)

**fijo fecha:** =DESREF(Fijo!$B$1;0;CONTARA(Fijo!$1:$1)-5;1;5)

**fijo mesa:** =DESREF(Fijo!$A$2;0;CONTARA(Fijo!$2:$2)-5;1;5)

**fijo silla:** =DESREF(Fijo!$A$3;0;CONTARA(Fijo!$3:$3)-5;1;5)



La estrategia Fijo siempre muestra las últimas 5 columnas, desplazándose automáticamente cuando agregás una nueva.



**El truco está en el argumento columnas:**

En Creciente era **0** (no te muevas).

En Fijo es **CONTARA(...)-5** (movete hasta los últimos 5).



**fijo\_fecha (fila 1):**

=DESREF(Fijo!$B$1; 0; CONTARA(Fijo!$1:$1)-5; 1; 5)



|**Argumento**|**Valor**|**Qué hace**|
|-|-|-|
|Inicio|$B$1|Empieza en B1|
|filas|0|No bajes|
|columnas|CONTARA($1:$1)-5|Movete hasta los últimos 5|
|alto|1|1 fila de alto|
|ancho|5|Siempre 5 columnas fijas|





**Ejemplo visual:**

Con 6 fechas → CONTARA devuelve 6 → 6-5 = 1 → se desplaza 1 columna → muestra **C1:G1:**

|06-may \| 07-may \| 08-may \| 09-may \| 10-may  ← 05-may queda afuera|
|-|





Con 7 fechas → CONTARA devuelve 7 → 7-5 = 2 → se desplaza 2 columnas → muestra **D1:H1:**

|07-may \| 08-may \| 09-may \| 10-may \| 11-may  ← 05 y 06-may quedan afuera|
|-|



**Diferencia clave con Creciente:**

||**Creciente**|**Fijo**|
|-|-|-|
|Ancho|**Dinamico (crece)**|**Fijo siempre en 5**|
|Al agregar fecha|Agrega barra|Se desplaza, sigue en 5|























###### **191. Proyecto del Día 14 y Solucion**

https://finance.yahoo.com/quote/EURUSD%3DX/history/?guccounter=1



**Fechas:** =DESREF('USD por EUR'!$A$1;CONTARA('USD por EUR'!$A:$A)-30;0;30;1)

**USD\_EUR:** =DESREF('USD por EUR'!$B$1;CONTARA('USD por EUR'!$B:$B)-30;0;30;1)



|**Argumento**|**Valor**|**Qué hace**|
|-|-|-|
|inicio|$A$1|Empezá en A1|
|Filas|CONTARA($A:$A)-30|Bajá hasta las últimas 30 filas|
|columnas|0|No te muevas de columna|
|alto|30|El bloque tiene 30 filas de alto|
|ancho|1|1 columna de ancho|



**Es la versión vertical del Fijo —** en vez de mostrar las últimas 5 columnas, muestra las últimas 30 filas.

\----



**Ejemplo visual:**

Con 100 fechas → CONTARA devuelve 100 **→ 100-30 = 70 →** baja 70 filas → muestra filas 71 a 100 (las últimas 30).



Al agregar fecha 101 → CONTARA devuelve **101 → 101-30 = 71** → baja 71 filas → muestra filas **72 a 101** → se desplaza solo ✅



**-----**

**pero este de aca es que que devuelve las filas?**

**lto30El bloque tiene 30 filas de alto**

**los 30 registros digo**



**R:**

Sí exacto. El 30 del alto le dice a DESREF "agarrá un bloque de 30 filas desde donde llegaste".



**Sin el 30:**

DESREF llega a la fila 71 → devuelve solo esa celda



**Con el 30:**

DESREF llega a la fila 71 → devuelve desde fila 71 hasta fila 100 → 30 filas



*Es como decirle: "una vez que te desplazaste hasta ahí, seleccioná 30 filas hacia abajo".*







**----**

**Lo siguiente que hacemos es agregar el grafico**

1. Insertamos el grafico de lineas
2. Tenemos que hacer las modificaciones en el grafico para que solamente muestee los ultimos 30 registros





**Diseño de grafico**➡️**Seleccionar datos**➡️

1. **En etiquetas del eje horizontal (categoria)➡️Click en "Editar":**

**='USD por EUR'!Fechas**



**2. Entradas de Leyenda (Series)**

Seleccionar en USD a EUR➡️Modificar➡️

2.1: Nombre de la serie sigue siendo el mismo: (='USD por EUR'!$B$1)

2.2: Valores de la serie: ='USD por EUR'!USD\_EUR







###### **Extra: para superponer 2 graficos**

**Diseño de grafico**➡️**Seleccionar datos**➡️

**1. Entradas de Leyenda (Series)**

pulsamos en agregar y volvemos a poner lo mismo que en el paso de: (**2. Entradas de Leyenda (Series)**)

1.1: Nombre de la serie sigue siendo el mismo: (='USD por EUR'!$B$1)

1.2: Valores de la serie: ='USD por EUR'!USD\_EUR



**Vamos a cambiar**➡️**Diseño de grafico**➡️ **cambiar tipo de grafico**➡️Elegimos para que sea de grafico **Combinado**➡️

1. **USD a EUR:** Linea
2. **USD a EUR:** Areas



damos a aceptar➡️pulsamos sobre el grafico➡️vamos a formato➡️relleno de la forma➡️establecer que sea degradado

