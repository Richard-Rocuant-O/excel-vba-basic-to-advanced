###### **166. Meta del Día 13**

Aprender a manipular bases de datos

Nos referiremos a ese concepto de manera mas liviana a: "Recolección ordenada y estructurada de datos"

Aprenderemos técnicas para poder gestionar la información de bd

Aprenderemos a:

1. Separar datos en columnas
2. validación de datos
3. planillas de búsqueda
4. importar datos
5. búsquedas en multiples bases
6. buscar datos concatenados





###### **167. IMPORTANTE VER COMO RECORDATORIO Separar Datos en Distintas Columnas en Excel: Archivo (167. Separar Datos en Distintas Columnas en Excel - Salarios)**

Repaso de concatenar (ya hecho): unir distintas cadenas de texto en una sola, pero esta vez se **usa el proceso contrario (dividir el contenido del texto en sus elementos)**

Click sobre una columna ➡️click "\*\*Datos"\*\*➡️Texto en columnas➡️

(paso a paso de en el Asistente para convertir texto en columnas paso 1/2/3)



###### **168. Validación de Datos en Excel: Archivo (168. Validación de Datos en Excel)**

➡️click \*\*"Datos"\*\*➡️Validación de datos

Criterios de validación:

1. Lista
2. (explicado en el archivo)





###### **169. Planilla de Búsqueda en Excel: Archivo (169. Planilla de Búsqueda en Excel)**

1. Hacemos uso de BUSCARV





###### **170. Importar Datos Desde un Texto (Excel 2016 o anterior): archivo (Salarios-Domicilios.txt | Salarios+-+Telefonos+\&+Mail.docx)**

Para excel

➡️click \*\*"Datos"\*\*➡️"Obtener datos externos"➡️click "desde un archivo de texto"



**Para World**

**Ctrl + e en word y ctrol c**➡️después te vas a excel y control v





###### **171. Importar Datos Desde un Texto (Excel 2019 o posterior): archivo (Salarios-Domicilios.txt | Salarios+-+Telefonos+\&+Mail.docx)**

Para txt:

Datos➡️De texto/CSV➡️





###### **172. SUPER COMPLETO: Buscar Datos en Distintas Bases: archivo (169. Planilla de Búsqueda en Excel)**

Campos nuevos agregados para buscar

1. Domicilio
2. Ciudad
3. Pais

usamos la hoja de domicilios

=BUSCARV($C$3;Domicilios!$A:$D;2;FALSO)

=BUSCARV($C$3;Domicilios!$A:$D;3;FALSO)

=BUSCARV($C$3;Domicilios!$A:$D;4;FALSO)







###### **173. Buscar Datos Concatenados en Excel: archivo (173. Buscar Datos Concatenados en Excel)**



1. **Teléfono:** =BUSCARV(CONCATENAR($C$5;" ";$C$7);Contactos!A:C;2;FALSO)
2. **Mail:** =BUSCARV(CONCATENAR($C$5;" ";$C$7);Contactos!A:C;3;FALSO)



usamos la hoja de contactos





###### **174. Manejar Inconsistencias en Excel: archivo (174. Manejar Inconsistencias en Excel)**

Cuando excel te da entre corchetes (\[]) significa que es opcional.





##### **Primer tratamiento**

**=SUSTITUIR(I5;" ";"")**

**----**

**Explicación de SUSTITUIR:**

**SUSTITUIR** tiene esta sintaxis completa:

|=SUSTITUIR(texto; texto\_original; texto\_nuevo; \[núm\_de\_ocurrencia])|
|-|

El parámetro opcional es **\[núm\_de\_ocurrencia].**



**¿Qué hace?**

Le dice a Excel **cuál de las ocurrencias** reemplazar cuando el texto buscado aparece más de una vez.



**Ejemplo práctico:**

Celda A1 contiene: **"casa bonita casa grande"**

|=SUSTITUIR(A1;"casa";"depto")<br />→  "depto bonita depto grande"   (reemplaza TODAS)<br /><br />=SUSTITUIR(A1;"casa";"depto";1)<br />→  "depto bonita casa grande"    (solo la 1ra ocurrencia)<br /><br />=SUSTITUIR(A1;"casa";"depto";2)<br />→  "casa bonita depto grande"    (solo la 2da ocurrencia)|
|-|



**Regla simple:**

|**\[núm\_de\_ocurrencia]**|**Resultado**|
|-|-|
|Omitido|Reemplaza todas las ocurrencias|
|1|Solo la **primera**|
|2 |Solo la **segunda**|
|3|Solo la **n-esima**|



En tu fórmula **=SUSTITUIR(I5;" ";"")** no se usa el opcional → reemplaza **todos** los espacios del texto de una vez.



|=BUSCARV(SUSTITUIR($A$18;" ";"");$A$2:$G$15;2;FALSO)<br />=BUSCARV(SUSTITUIR($A$18;" ";"");$A$3:$G$15;2;FALSO)<br />=BUSCARV(SUSTITUIR($A$18;" ";"");$A$4:$G$15;2;FALSO)<br />=BUSCARV(SUSTITUIR($A$18;" ";"");$A$5:$G$15;2;FALSO)<br />=BUSCARV(SUSTITUIR($A$18;" ";"");$A$6:$G$15;2;FALSO)<br />=BUSCARV(SUSTITUIR($A$18;" ";"");$A$7:$G$15;2;FALSO)|
|-|





**USO DE CTROL + L para reemplazar (el snooshot esta en el archivo excel)**



**----**

##### **Segundo tratamiento**

**=BUSCARV(VALOR.NUMERO(SUSTITUIR($B$21;" ";""));B2:G15;2;FALSO)**



|**Explicación<br />**=BUSCARV(VALOR.NUMERO(SUSTITUIR($B$21;" ";""));B2:G15;2;FALSO)<br />Se agregó **VALOR.NUMERO** — trabajando de adentro hacia afuera:<br />**Paso 1 — SUSTITUIR:<br />*SUSTITUIR($B$21;" ";"")<br /><br />***"VVG 600" → "VVG600" (elimina el espacio)<br /><br />**Paso 2 — VALOR.NUMERO:<br />*VALOR.NUMERO("VVG600")<br /><br />***Convierte el resultado de texto a número... pero acá hay algo importante: la matrícula es texto (tiene letras), así que VALOR.NUMERO no aplica realmente acá — lo que hace es asegurar que el tipo de dato sea compatible con lo que hay en la columna A de la tabla.<br /><br />**Paso 3 — BUSCARV:<br />*Busca "VVG600" en columna A (Matrícula) y devuelve columna 2 → Teléfono → 5559910 ✅<br /><br />¿Por qué se agregó VALOR.NUMERO?<br />***Porque en la fila 18 se ve que los números como Salario (3200000), Fch comienzo (33823) y Fch nacimiento (25443) aparecen sin formato — eso indica que B21 tenía el dato como texto y los resultados se desformateaban. VALOR.NUMERO fuerza la conversión para que Excel los trate correctamente.<br />|
|-|







###### **175. Concatenar Búsquedas en Excel: archivo (175. Concatenar Búsquedas en Excel**)

&#x09;

"=BUSCARV(CONCATENAR(BUSCARV($C$3;'Base de datos'!$A:$C;2;FALSO);" ";BUSCARV(Busqueda!$C$3;'Base de datos'!$A:$C;3;FALSO));Contactos!$A:$C;2;FALSO)

"=BUSCARV(CONCATENAR(BUSCARV($C$3;'Base de datos'!$A:$C;2;FALSO);" ";BUSCARV(Busqueda!$C$3;'Base de datos'!$A:$C;3;FALSO));Contactos!$A:$C;3;FALSO)

|**Capa 1 — Primer BUSCARV (Nombre):<br />**BUSCARV($C$3;'Base de datos'!$A:$C;2;FALSO)<br />- Busca el ID de C3 en la hoja "Base de datos"<br />- Devuelve columna 2 → **Nombre** → **"Amalia"<br /><br />Capa 2 — Segundo BUSCARV (Apellido):<br />**BUSCARV(Busqueda!$C$3;'Base de datos'!$A:$C;3;FALSO)<br />- Busca el mismo ID en la misma hoja<br />-Devuelve columna 3 → **Apellido →** "Vergara"<br /><br />**Capa 3 — CONCATENAR (une los dos):<br />**CONCATENAR("Amalia";" ";"Vergara")<br />→ "Amalia Vergara"<br /><br />**Capa 4 — BUSCARV exterior (busca en Contactos):<br />**BUSCARV("Amalia Vergara";Contactos!$A:$C;2;FALSO)<br />- Busca "Amalia Vergara" en la hoja Contactos columna A<br />- Devuelve columna 2 → Teléfono → 5559807 ✅|
|-|



**¿Por qué tan complejo?**

Porque la planilla de Búsqueda solo tiene el **ID** (C3). El ID está en "Base de datos", pero los contactos están en "Contactos" con nombre completo. Entonces hay que:

ID → buscar Nombre y Apellido → unirlos → buscar en Contactos

Es un BUSCARV encadenado entre 3 hojas distintas.







###### **176. Uniendo Todo: Archivo (176. Uniendo Todo**): **archivo (176. Uniendo Todo)**

##### **Recordatorio de K.ESIMO.MENOR** devuelve el k-ésimo valor más pequeño de un rango.



**Sintaxis:**

=K.ESIMO.MENOR(rango; k)

* **rango** -> El conjunto de números
* **k ->** qué posición querés (1° menor, 2° menor, etc.)



**Ejemplo practico:**

Tenés estos números: **{5, 2, 8, 1, 9, 3}**

|=K.ESIMO.MENOR(A1:A6; 1)  →  1   (el más pequeño)<br />=K.ESIMO.MENOR(A1:A6; 2)  →  2   (el 2do más pequeño)<br />=K.ESIMO.MENOR(A1:A6; 3)  →  3   (el 3ro más pequeño)|
|-|



**¿Para qué lo usamos en el curso?**

En el ejercicio de resultados múltiples lo combinaste con **SI** matricial para extraer todos los registros de una persona:

=K.ESIMO.MENOR(SI($A$2:$A$17="Martín"; FILA($A$2:$A$17)); 1)



El **SI** generaba una lista como **{FALSO; 3; FALSO; FALSO; 8; FALSO}** y **K.ESIMO.MENOR** ignoraba los **FALSO** y sacaba solo los números reales — las filas donde estaba "Martín" — de menor a mayor, uno por uno al arrastrar.



**------**

|Recordatorio de **FILA(referencia)**|
|-|



**Ejemplos simples:**

|=FILA(A1)   →  1<br />=FILA(A5)   →  5<br />=FILA(A10)  →  10|
|-|



**Cuando se usa con un rango como en tu fórmula:**

|FILA($A$2:$A$17)|
|-|



No devuelve un solo número — devuelve un **array completo:**

{2; 3; 4; 5; 6; 7; 8; 9; 10; 11; 12; 13; 14; 15; 16; 17}

Es decir, los números de fila reales de Excel para ese rango.



**¿Para qué sirve dentro de K.ESIMO.MENOR+SI?**

El SI necesita saber en qué fila física está cada coincidencia. FILA() le da esa información:

|SI($A$2:$A$17="Martín"; FILA($A$2:$A$17))<br />→ {FALSO; 3; FALSO; FALSO; FALSO; FALSO; 8; FALSO...}|
|-|



Donde encuentra "Martín" → pone el número de fila real (3, 8...)

Donde no → pone **FALSO**



Después **K.ESIMO.MENOR** ignora los **FALSO** y saca solo los números, y **INDICE** usa esos números para ir a buscar el valor en esa fila exacta.



##### **LO NUEVO**

1. ###### **=K.ESIMO.MENOR(SI('Base de Datos'!$A:$I='Búsqueda por Nombre'!$C$4;FILA('Base de Datos'!$A:$I));FILA('Base de Datos'!1:1))**



|**Capa 1 — SI matricial:<br />**SI('Base de Datos'!$A:$I='Búsqueda por Nombre'!$C$4; FILA('Base de Datos'!$A:$I))<br />- Recorre **toda** la hoja Base de Datos (columnas A a I)<br />- Compara cada celda con **$C$4 ->** "Elena"<br />- Donde encuentra "Elena" → devuelve el número de fila real<br />- Donde no -> devuelve **FALSO<br />Resultado: {FALSO; FALSO; FALSO; ...; 13; FALSO; ...}<br />**(fila 13 porque Elena Perez está ahí)<br /><br />**Capa 2 — K.ESIMO.MENOR:<br />**K.ESIMO.MENOR({...}; FILA('Base de Datos'!1:1))<br />- Ignora los **FALSO<br />**- **FILA('Base de Datos'!1:1)** = 1 → saca el 1° menor → fila 13<br />- Al arrastrar → **FILA(2:2)** = 2 → saca el 2° menor → siguiente fila con "Elena"<br /><br />**¿Por qué busca en A:I completo y no solo en columna B (Nombre)?<br />**Porque así encuentra "Elena" aunque aparezca en **cualquier columna** — nombre, apellido, cargo, etc. Es una búsqueda más amplia.<br /><br />|
|-|





###### **2. =INDICE('Base de Datos'!$A:$J; K.ESIMO.MENOR(SI('Base de Datos'!$A:$J='Búsqueda por Nombre'!$C$4;FILA('Base de Datos'!$A:$J));FILA('Base de Datos'!1:1));4)**



**Fórmula 2 — INDICE + K.ESIMO.MENOR + SI matricial: Sirve para devolver el carácter**

|=INDICE('Base de Datos'!$A:$J;<br />    K.ESIMO.MENOR(<br />        SI('Base de Datos'!$A:$J='Búsqueda por Nombre'!$C$4;<br />            FILA('Base de Datos'!$A:$J));<br />        FILA('Base de Datos'!1:1));<br />4)|
|-|



**De adentro hacia afuera:**

**1. SI matricial** → recorre toda la tabla A:J buscando el nombre de C4. Donde lo encuentra devuelve el número de fila real, donde no → FALSO.

**2. K.ESIMO.MENOR** → ignora los FALSO y extrae el k-ésimo número de fila. FILA(...!1:1) vale 1 en la primera fila, 2 en la segunda, etc. — actúa como contador automático al arrastrar.

**3. INDICE →** va a esa fila en la tabla y devuelve la columna 4 (Seccional en este caso).





###### **3. =SI.ERROR(INDICE('Base de Datos'!$A:$J; K.ESIMO.MENOR(SI('Base de Datos'!$A:$J='Búsqueda por Nombre'!$C$4;FILA('Base de Datos'!$A:$J));FILA('Base de Datos'!1:1));4);"")**

**Fórmula 3 — igual pero envuelta en SI.ERROR**

|=SI.ERROR(<br />    INDICE(...);<br />"")|
|-|

Cuando K.ESIMO.MENOR ya no encuentra más resultados devuelve #¡NUM!. SI.ERROR captura ese error y muestra celda vacía "" en vez del error.



**Regla:** siempre envolver con SI.ERROR cuando arrastrás la fórmula hacia abajo para evitar errores visibles al quedarse sin resultados.





###### **4. Fórmula 4 — Domicilio: =SI.ERROR(BUSCARV(C8;Domicilios!A:D;2;FALSO);"")**

**=SI.ERROR(BUSCARV(C8;Domicilios!A:D;2;FALSO);"")**



|**¿Qué hace?<br />**- **C8** → el ID del empleado encontrado en la tabla de resultados<br />- Busca ese ID en la hoja Domicilios columna A<br />- Devuelve columna 2 → Domicilio → **"Calle Inventada 12" ✅<br />**- **SI.ERROR(..."")** → si no encuentra nada muestra celda vacía|
|-|





###### **5. Fórmula 5 — Ubicación: =SI.ERROR(BUSCARH(E8;Ubicación!A:G;2;FALSO);"")**

|**¿Qué hace?<br />**- E8 → la Facultad del empleado (ej: "Administración")<br />- Busca esa Facultad en la fila 1 de la hoja Ubicación (los encabezados: Administración, Ingeniería, Medicina...)<br />- Devuelve **fila 2** → el Edificio correspondiente → "Edificio 1" ✅<br />- SI.ERROR(..."") → celda vacía si no encuentra<br />|
|-|



###### **¿Por qué una usa BUSCARV y la otra BUSCARH?**

||**Buscar en** |**Direccion**|
|-|-|-|
|Domicilios|ID en columna A|Vertical -> BUSCARV|
|Ubicación|Facultad en fila 1|Horizontal -> BUSCARH|



La hoja Ubicación tiene las facultades como **encabezados de columna** (horizontal), por eso necesita BUSCARH en vez de BUSCARV.

**-------**

##### **diferencia entre buscarh y buscarv**

**BUSCARV →** busca en una **columna** (vertical)

* Los datos están organizados en filas hacia abajo



**BUSCARH → busca en una fila (horizontal)**

* Los datos están organizados en columnas hacia la derecha



**Regla Simple:**

* Tabla normal con encabezados arriba → BUSCARV
* Tabla girada con encabezados a la izquierda → BUSCARH







###### **177. Detalles Finales**

**1: Agregar lista desplegable**

Datos➡️quitar duplicados➡️

Datos➡️Validación de datos➡️



Para eliminar validación de datos

Datos➡️Validación de Datos➡️Click en **"Borrar todos" (**abajo a la izquierda)➡️aceptar





**2. Nuevo: Hacemos que el usuario no pueda interactuar con ninguna otras partes de la hoja**

**2.1** Click derecho en "Nombre de pila"➡️Formato de celdas➡️Descheck en **bloqueada**

**2.2** Después a seleccionar toda la tabla➡️ir a REVISAR➡️Click Proteger la hoja➡️

**SOLAMENTE CHECK EN** "Seleccionar celdas desbloqueadas" y "Proteger hoja y contenido de celdas bloqueadas"



Para desbloquear hoja solo dar click en **"Desbloquear hoja"**



**3. Llenar el de Total de resultados**

2 tipos de contadores

3.1 contar.si(rango;criterio)

3.2 contara(valor1;\[valor2], etc)



1. El primero utilizado: =CONTAR.SI('Base de Datos'!B:B;'Búsqueda por Nombre'!C4)



**2.** Para concatenar "se han encontrado x de xx"

=CONCATENAR(CONTAR.SI('Base de Datos'!B:B;'Búsqueda por Nombre'!C4);" de";CONTARA('Base de Datos'!B2:B115))

**Nota:** Si seleccionamos todas las columnas, poner el -1 asi: CONTARA('Base de Datos'!B2:B115-1))



###### 

###### **179. Solución al Proyecto del Día 13: Archivo (Proyecto+Día+13+-+Base)**

**NUEVO:** para separar columna completa en BD pacientes. Seleccionar columna completa en "Nombre Completo" **después de agregar columna vacia**

Datos➡️Texto en columnas➡️Check en delimitados, hacer click en siguiente➡️check Tabulación y check en Espacio, dar click en siguiente➡️









