###### **217. Meta del día**

Repaso y consultas de las 16 secciones listas (antes de pasar a programación de excel)











###### **218. Función ALEATORIO.ENTRE en Excel (GENERAR UNA PATENTE)**



Funciones usadas:

1. **=BUSCARV(ALEATORIO.ENTRE(1;26);tabla;2;FALSO)**
2. **=ALEATORIO.ENTRE(0;9)**
3. **=G4\&H4\&"-"\&I4\&J4\&K4\&"-"\&L4**



\[GANTT-PLACAS-ALEATORIO]: Generar datos aleatorios (placas, fechas, números) usando ALEATORIO.ENTRE + BUSCARV sobre tabla de referencia A-Z/1-26, concatenar con \&, fijar resultados con Pegado especial → Valores para que no cambien al recalcular.

Cuando me pases ese código te voy dando el paso a paso.























###### **219. Concatenar Titulos de Columnas según su participación**



**1ra formula:** =SI(SUMA(A3:C3)=0;"no hubo gastos";"pendiente")

**2da formula:** =CONCATENAR(SI(A3>0;$A$2\&" ";"");SI(B3>0;$B$2\&" ";"");SI(C3>0;$C$2\&" ";""))

**3ra formula:**

Reemplazar esto de aca:

=SI(SUMA(A3:C3)=0;"no hubo gastos";"pendiente")

a:

=SI(SUMA(A3:C3)=0;"no hubo gastos";CONCATENAR(SI(A3>0;$A$2\&" ";"");SI(B3>0;$B$2\&" ";"");SI(C3>0;$C$2\&" ";"")))



|\[GASTOS-CONCATENAR-SI]: Problema: columna que muestre qué tipos de gastos tuvo cada registro (Combustible, Peaje, Viáticos) concatenados en una frase.<br />Solución en 3 fases:<br />Fase 1 → SI con SUMA para detectar si hay gastos o no → "no hubo gastos" / "pendiente"<br />Fase 2 → CONCATENAR con SI por cada columna, cada SI pregunta si el valor es >0, si sí devuelve el título de columna con espacio, si no devuelve vacío ""<br />Fase 3 → Anidar fase 2 dentro del "pendiente" de fase 1, eliminando columnas auxiliares<br />Fórmulas finales:<br />=SI(SUMA(A3:C3)=0;"no hubo gastos";CONCATENAR(SI(A3>0;$A$2\&" ";"");SI(B3>0;$B$2\&" ";"");SI(C3>0;$C$2\&" ";"")))<br />Cuando me pases el código \[GASTOS-CONCATENAR-SI] te doy el paso a paso. ✅|
|-|

















###### **220: Concatenar Títulos con Texto en Excel**



Aca aprendemos a hacer lo mismo, pero para texto (en vez de con números)



**1ra formula:** =SI(ALEATORIO.ENTRE(1;2)=1;"";"gasto") **(esta se usa solo para generar)**

**2da formula:** =CONCATENAR(SI(F3="";"";$F$2\&" ");SI(G3="";"";$G$2\&" ");SI(H3="";"";$H$2))



|\[GASTOS-TEXTO-CONCATENAR]: Mismo problema que \[GASTOS-CONCATENAR-SI] pero cuando las celdas contienen texto ("gasto" o vacío) en lugar de números, por lo que no se puede usar SUMA.<br />Solución:<br />**Fase 1** → Generar datos aleatorios de texto con:<br />=SI(ALEATORIO.ENTRE(1;2)=1;"";"gasto")<br /><br />Luego pegar como valores para fijarlos.<br />**Fase 2** → En lugar de A3>0 se pregunta si la celda está vacía ="":<br />=SI(A3="";"";$A$2\&" ")<br /><br />**Fase 3** → CONCATENAR los 3 SI directamente sin necesidad de anidar con SUMA:<br />=CONCATENAR(SI(A3="";"";$A$2\&" ");SI(B3="";"";$B$2\&" ");SI(C3="";"";$C$2))<br /><br />**Diferencia clave con \[GASTOS-CONCATENAR-SI]:<br /><br />**\| \| Numérico \| Texto \|<br />\|---\|---\|---\|<br />\| Detectar vacío \| `>0` \| `=""` \|<br />\| Detectar todo vacío \| `SUMA()=0` \| No necesario \|<br />\| Fórmula final \| Con SI anidado \| CONCATENAR directo \|<br /><br />Cuando me pases \[GASTOS-TEXTO-CONCATENAR] te doy el paso a paso. ✅|
|-|





















###### **221: Extraer Números en Excel**



Usaremos 2 funciones

1. Encontrar
2. Extraer



**1ra formula:** =ENCONTRAR("54";B4;1)

**2da formula (concatenando ENCONTRAR):** =EXTRAE(B4;ENCONTRAR("54";B4;1);12)



**\[EXTRAER-TELEFONO]:** Extraer números de teléfono incrustados dentro de cadenas de texto/números largas, cuando todos los teléfonos tienen un prefijo conocido (ej: 54) y longitud fija (ej: 12 caracteres).

Solución en 2 funciones anidadas:



**Función 1 → ENCONTRAR** localiza en qué posición empieza el prefijo:

=ENCONTRAR("54";B4;1)



**Función 2 → EXTRAE** saca los caracteres desde esa posición:

=EXTRAE(B4;ENCONTRAR("54";B4;1);12)

Lógica:

|**Argumento**|**Valor**|**Que hace**|
|-|-|-|
|texto|B4|De donde extraer|
|Posicion inicial|ENCONTRAR("54";B4;1)|Dónde empieza el teléfono|
|núm caracteres|12|Largo fijo del teléfono|



**Requisitos para que funcione:**

* Prefijo conocido y único en el texto (54)
* Longitud fija del número a extraer (12)



Cuando me pases **\[EXTRAER-TELEFONO]** te doy el paso a paso.













































###### **222: Vincular un Grafico Dinámico con un Desplegable en Excel**



Te posiciones en cualquier parte de la tabla y usas **CTROL + T**



**MisDatos:** =desref(Hoja1!$A$1;1;2;1;3)

**MiLista:** =Hoja1!$A$2:$A$4





**1ra formula:** =COINCIDIR($A$1;Hoja1!$A:$A;0)

**2da formula (le agregamos -1 ya que tiene encabezdo):** =COINCIDIR($A$1;Hoja1!$A:$A;0)-1



**En administrador de nombres:
3ra formula:**

=DESREF(Hoja1!$A$1;COINCIDIR(Hoja2!$A$1;Hoja1!$A:$A;0)-1;2;1;3)



**Click derecho en la barra:**

1. Seleccionar datos



**Modificar serie**

**Nombre de la serie: =Hoja2!$A$1:$B$1**

**Valores de la serie: =Hoja1!MisDatos**







\[GRAFICO-DINAMICO-DESPLEGABLE]: Gráfico que cambia automáticamente según lo que se elija en un desplegable, usando rango dinámico con DESREF + COINCIDIR.

Estructura:



Hoja1 → tabla de datos con Control+T

Hoja2 → desplegable + gráfico



Rangos con nombre:

MiLista   = Hoja1!$A$2:$A$4          (lista del desplegable)

MisDatos  = DESREF(Hoja1!$A$1;COINCIDIR(Hoja2!$A$1;Hoja1!$A:$A;0)-1;2;1;3)

Fórmulas intermedias:

=COINCIDIR($A$1;Hoja1!$A:$A;0)     (posición del registro)

=COINCIDIR($A$1;Hoja1!$A:$A;0)-1   (con -1 por encabezado)

Configuración del gráfico:

Nombre de la serie:  =Hoja2!$A$1:$B$1

Valores de la serie: =Hoja1!MisDatos

Flujo: Desplegable cambia → COINCIDIR detecta fila → DESREF construye rango → gráfico se actualiza.

Cuando me pases \[GRAFICO-DINAMICO-DESPLEGABLE] te doy el paso a paso. ✅





























###### **223: Sumas Selectivas en Excel**



=SUMAR.SI(Hoja1!A:A;Hoja2!A2;Hoja1!B:B)



**\[SUMAR-SI-EMPRESAS]:** Sumar pagos por empresa desde una lista larga con registros repetidos, de forma dinámica.



**Fase 1 →** Obtener lista única de empresas:



* Copiar columna de empresas → pegar en hoja nueva
* **Datos → Quitar duplicados →** quedan solo empresas únicas
* Ordenar alfabéticamente manual si es necesario



**Fase 2** → SUMAR.SI por cada empresa:

=SUMAR.SI(Hoja1!$A:$A; A2; Hoja1!$B:$B)





|**Argumento**|**Qué es**|
|-|-|
|**Hoja1!$A:$A**|Columna donde están los nombres de empresa|
|**A2**|Empresa que estamos buscando|
|**Hoja1!$B:$B**|Columna de donde saca los montos a sumar|





**Ventaja clave:** al usar columnas completas **($A:$A**) en lugar de rangos fijos, si se agregan nuevos pagos el resultado se actualiza automáticamente.

**Verificación:** suma de todos los totales debe coincidir con la suma de toda la columna de pagos.

Cuando me pases **\[SUMAR-SI-EMPRESAS]** te doy el paso a paso. ✅

































###### **224: SUMAR.SI con Rangos Dinámicos en Excel**



**1ra formula:**
=COINCIDIR($A2;Depósito!1:1;0)



**2da formula:**

=DESREF(Depósito!$A:$A;0;COINCIDIR($A2;Depósito!1:1;0)-1)



**3ra formula modificada (casi listo):** =SUMAR.SI(Depósito!$D:$D;Resumen!B$1;DESREF(Depósito!$A:$A;0;COINCIDIR($A2;Depósito!$1:$1;0)-1))



**4ra formula modificada:** =SI.ERROR(SUMAR.SI(Depósito!$D:$D;Resumen!C$1;DESREF(Depósito!$A:$A;0;COINCIDIR($A8;Depósito!$1:$1;0)-1));"")





\---------------

**Paso a paso de la formula:** =SI.ERROR(SUMAR.SI(Depósito!$D:$D;Resumen!B$1;DESREF(Depósito!$A:$A;0;COINCIDIR($A2;Depósito!$1:$1;0)-1));"")

***------Paso 1 - COINCIDIR encuentra la columna de la fecha------***
=SI.ERROR(SUMAR.SI(Depósito!$D:$D;Resumen!B$1;DESREF(Depósito!$A:$A;0;**COINCIDIR($A2;Depósito!$1:$1;0)-1**));"")

COINCIDIR($A2;Depósito!$1:$1;0)-1

Busca la fecha que esta en **$A2** (ej: **01-04-19)** dentro de la **fila 1** de la hoja Deposito

* Si la encuentra en la columna 5 -> devuelve **5-1 = 4
-** El **-1** descuenta la columna A que no es fecha



**------Paso 2 — DESREF construye la columna correcta------**
SI.ERROR(SUMAR.SI(Depósito!$D:$D;Resumen!B$1;DESREF(Depósito!$A:$A;0;COINCIDIR($A2;Depósito!$1:$1;0)-1));"")

DESREF(Depósito!$A:$A;0;4)

Arranca en la columna A y se desplaza 4 columnas a la derecha -> llega a la columna de esa fecha especifica.



**------Paso 3 — SUMAR.SI suma por descripción------**

SUMAR.SI(Depósito!$D:$D; Resumen!B$1; columna de fecha)



|**Argumento**|**Valor**|**Que hace**|
|-|-|-|
|Rango|Depósito!$D:$D|Columna donde están Carga, Despacho, etc.|
|criterio|Resumen!B$1|La descripción que busca (ej: "Carga")|
|rango suma|columna de DESREF|Los números de esa fecha|



**------Paso 4 — SI.ERROR oculta errores------**

SI.ERROR(...;"")



Si la fecha no existe o la descripcion no se encuentra -> muestra celda vacia en lugar de #N/D.









|\*\*P: pero hay varios valores que son de carga de la fecha 01-04-19. osea que coincidir te lo da como arreglo?<br /><br />\*\*No, COINCIDIR solo devuelve un número — la posición de la columna.<br /><br />El que maneja múltiples valores es SUMAR.SI. Así funciona el flujo completo:<br /><br />COINCIDIR  →  devuelve 4  (posición de la columna 01-04-19)<br />DESREF     →  devuelve la columna E completa<br />SUMAR.SI   →  recorre TODA esa columna buscando "Carga" en D<br />               y suma TODOS los valores que encuentre<br />Visualmente en los datos<br />D (Descripción)	        \*\*E (01-04-19)<br />\*\*Carga	                5<br />Despacho	        7<br />Carga	                8<br />Carga	                2<br /><br />**SUMAR.SI** encuentra las 3 filas donde dice "Carga" y suma **5 + 8 + 2 = 15.<br /><br />En resumen: COINCIDIR** y **DESREF** solo **ubican la columna correcta.** El que maneja múltiples valores es **SUMAR.SI.<br />**|
|-|



|\*\*\[SUMAR-SI-FECHAS-HORIZONTAL]\*\*: Resumir datos de una tabla horizontal (fechas como columnas) en una tabla resumen, donde hay que sumar por actividad Y por fecha simultáneamente.<br /><br />\*\*Problema:\*\* Los datos están horizontales (fechas como columnas) entonces SUMAR.SI normal no funciona directamente — necesita encontrar primero qué columna es la fecha correcta.<br /><br />\*\*Solución en 3 capas anidadas:\*\*<br /><br />`<br />=SI.ERROR(SUMAR.SI(Depósito!$D:$D;Resumen!B$1;DESREF(Depósito!$A:$A;0;COINCIDIR($A2;Depósito!$1:$1;0)-1));"")<br />`<br /><br />\*\*Capa 1\*\* → `COINCIDIR` encuentra en qué columna está la fecha:<br />`<br />COINCIDIR($A2;Depósito!$1:$1;0)-1<br />`<br /><br />\*\*Capa 2\*\* → `DESREF` va a esa columna:<br />`<br />DESREF(Depósito!$A:$A;0;resultado COINCIDIR)<br />`<br /><br />\*\*Capa 3\*\* → `SUMAR.SI` suma por actividad en esa columna:<br />`<br />SUMAR.SI(Depósito!$D:$D;Resumen!B$1;columna DESREF)<br />`<br /><br />\*\*Capa 4\*\* → `SI.ERROR` oculta errores de fechas vacías:<br />`<br />SI.ERROR(...;"")<br />`<br /><br />\*\*Referencias importantes:\*\*<br /><br />\| Referencia \| Por qué \|<br />\|---\|---\|<br />\| `$D:$D` absoluta \| Siempre busca actividades en columna D \|<br />\| `B$1` fila fija \| Siempre toma el título de la fila 1 \|<br />\| `$A2` columna fija \| Siempre busca fecha en columna A \|<br /><br />Cuando me pases \*\*\[SUMAR-SI-FECHAS-HORIZONTAL]\*\* te doy el paso a paso. ✅|
|-|















































###### **225: Buscar Imágenes en Excel**



Seleccionar todas las celdas y

Sección **Formulas -> Crear nombres a partir de selección >** Check en **"Columna izquierda"**







Después si nos situamos en la celda de por ejemplo **C2,** seleccionamos la hoja de pegado (**IMPORTANTE PARA QUE NOS SALGA PARA PEGAR CON VINCULO DE IMAGEN)**



nos situamos en "Búsqueda" y hacemos un pegado especial con vinculo **para imagen (imagen vinculada)** a **F5**

**Que es esto?:**
Es un enlace al contenido de la celda, en donde se ve: =Catálogo!$C$2





Otro paso a hacer es:

Seleccionar desde **B2:B5**

Le damos de nombre **arboles**



Vamos a Datos -> **Validación de Datos ->**

**Validación de datos:**

**Permitir:** Lista
**Origen:** =arboles







Después vamos a:

**Formulas -> Administrador de nombres -> Nuevo ->**

**Nombre nuevo:**

Nombre: miniatura

Se refiere: =indirecto(Búsqueda!$E$5)



Después cambiamos la referencia a esa celda para que ya no sea solo: **=Catálogo!$C$2**

Lo cambiamos a = miniatura





|\[BUSCADOR-IMAGENES-EXCEL]: Crear un buscador visual en Excel donde al elegir un nombre en un desplegable aparezca la imagen correspondiente, usando imagen vinculada + INDIRECTO.<br />Estructura:<br /><br />Hoja Catálogo → nombres en columna B, imágenes en columna C<br />Hoja Búsqueda → desplegable en E5 + imagen vinculada en F5<br /><br /><br />Paso 1 — Nombrar las celdas de imágenes:<br /><br />Seleccionar todas las celdas del catálogo<br />Fórmulas → Crear nombres a partir de selección → check en Columna izquierda<br />Cada celda C queda con el nombre del árbol (cedro, nogal, etc.)<br /><br /><br />Paso 2 — Pegar imagen vinculada:<br /><br />Pararse en celda C2 del catálogo (la celda, NO la imagen) → Ctrl+C<br />Ir a hoja Búsqueda → click derecho en F5 → Pegado especial → Imagen vinculada<br />La barra de fórmulas mostrará: =Catálogo!$C$2<br /><br /><br />Paso 3 — Lista desplegable:<br /><br />Seleccionar B2:B5 del catálogo → ponerle de nombre arboles<br />En Búsqueda → Datos → Validación de datos:<br /><br />Permitir: Lista<br />Origen:   =arboles<br /><br />Paso 4 — Rango dinámico en Administrador de nombres:<br /><br />Fórmulas → Administrador de nombres → Nuevo<br /><br />Nombre:      miniatura<br />Se refiere:  =INDIRECTO(Búsqueda!$E$5)<br /><br />Paso 5 — Vincular imagen al desplegable:<br /><br />Click en la imagen vinculada en F5<br />En barra de fórmulas cambiar:<br /><br />=Catálogo!$C$2   →   =miniatura<br /><br />Flujo:<br />Desplegable E5 cambia →<br />INDIRECTO lee el nombre →<br />apunta a celda del catálogo →<br />imagen vinculada F5 muestra esa celda<br />Cuando me pases \[BUSCADOR-IMAGENES-EXCEL] te doy el paso a paso. ✅|
|-|





















































###### **226: Desplegables Dependientes en Excel**



1. En B3:B6 asignar "alimentos"
2. D3:D8: carnes
3. F3:F8: pastas
4. H3:H8: tartas
5. J3:J8: pescados



Para Tipo de Comida vamos a **Datos -> Validación de datos -> Origen**

**Permitir:** Lista

**Origen 1:** alimentos



Para Receta vamos a **Datos -> Validación de datos -> Origen:**

**Permitir:** Lista

\*\*Origen 2: =\*\*indirecto($E$14)





|**\[DESPLEGABLES-DEPENDIENTES]:** Dos desplegables encadenados donde el segundo cambia su contenido según lo elegido en el primero, usando rangos con nombre + INDIRECTO.<br />Rangos con nombre:<br />B3:B6  → alimentos  (Carnes, Pastas, Tartas, Pescados)<br />D3:D8  → carnes<br />F3:F8  → pastas<br />H3:H8  → tartas<br />J3:J8  → pescados<br />Desplegable 1 — Tipo de Comida (celda E14):<br />Datos → Validación de datos<br />Permitir: Lista<br />Origen:   =alimentos<br />Desplegable 2 — Receta:<br />Datos → Validación de datos<br />Permitir: Lista<br />Origen:   =INDIRECTO($E$14)<br />Flujo:<br />Desplegable 1 elige "Carnes" →<br />INDIRECTO lee "Carnes" →<br />busca el rango llamado "carnes" →<br />Desplegable 2 se llena con esa lista<br />Clave: los nombres de los rangos secundarios deben coincidir exactamente con los valores del desplegable principal, de lo contrario INDIRECTO no encuentra el rango y da error.|
|-|







































































###### **227: Desplegables Dependientes con Rangos Dinámicos en Excel**



Se puede hacer 2 desplegables que sean dependientes entre si, pero siempre y cuando el nombre rango sea estatico.
Cuando es un nombre dinamico el desplegable no nos permite tomar esa posibilidad



Validación de dato no incorpora **para rangos dinámicos.**



Por ejemplo vamos a **subcategoría** vamos a **datos -> validación de datos ->**

Permitir: Lista

Origen: =indirecto($H$2)



El sistema no nos permitirá porque campo B, C, D y E son dinámicos, es decir:

1. **Subcat1:** =DESREF(Hoja1!$B$1;1;0;6;1)
2. **Subcat2:** =DESREF(Hoja1!$C$1;1;0;6;1)
3. **Subcat3:** =DESREF(Hoja1!$D$1;1;0;6;1)
4. **Subcat4:** =DESREF(Hoja1!$E$1;1;0;6;1)





**Funcion Nueva:** CARACTER (te devolviera el numero asscii de una letra)

\------

**Formula:** =COINCIDIR(H2;A:A;0)

**CARACTER:** =CARACTER(64)

**CARÁCTER + COINCIDIR:** =CARACTER(64+H9)

**Nombre Fila:** =CARACTER(64+H9)\&":"\&CARACTER(64+H9)

**-----**



Si se puede construir la formula que construye a ese rango dinámicamente dentro de origen en **validación de datos.**

**CONTARA + INDIRECTO:**

=CONTARA(INDIRECTO(CARACTER(64+COINCIDIR(H2;A:A;0))\&":"\&CARACTER(64+COINCIDIR(H2;A:A;0))))-1



**Entonces combinando todo:**

|**DESREF**|=DESREF(|
|-|-|
|**referencia inicial**|A1;|
|**desviación filas**|1;|
|**desviación columnas**|COINCIDIR(H2;1:1;0)-1;|
|**cantidad filas**|CONTARA(INDIRECTO(CARACTER(64+H9)\&":"\&CARACTER(64+H9)))-1;|
|**cantidad columnas**|1)|



Vamos ahora a **Datos -> Validación de datos ->** y pegamos:

**=DESREF(**

**A1;**

**1;**

**COINCIDIR(H2;1:1;0)-1;**

**CONTARA(INDIRECTO(CARACTER(64+H9)\&":"\&CARACTER(64+H9)))-1;**

**1)**





**----**

|**\[DESPLEGABLES-DINAMICOS-CARACTER]:** Dos desplegables dependientes cuando los rangos secundarios son **dinámicos** (DESREF), ya que validación de datos no acepta INDIRECTO con rangos dinámicos directamente.<br /><br />**Por qué no funciona el método normal:<br />**=INDIRECTO($H$2)   ❌  con rangos dinámicos<br /><br />Validación de datos no puede resolver rangos dinámicos via INDIRECTO.<br /><br />\*\*Rangos dinámicos existentes:<br /><br />\*\*Subcat1: =DESREF(Hoja1!$B$1;1;0;6;1)<br />Subcat2: =DESREF(Hoja1!$C$1;1;0;6;1)<br />Subcat3: =DESREF(Hoja1!$D$1;1;0;6;1)<br />Subcat4: =DESREF(Hoja1!$E$1;1;0;6;1)<br /><br />**Función nueva — CARACTER:** Convierte número ASCII en letra:<br />=CARACTER(64)   →   @<br />=CARACTER(65)   →   A<br />=CARACTER(66)   →   B<br /><br />Clave: **64** es el número anterior a **A**, entonces **64 + n** da la letra n del abecedario.<br /><br />\*\*Fórmulas intermedias:<br />\*\*COINCIDIR:           =COINCIDIR(H2;A:A;0)<br />CARACTER+COINCIDIR:  =CARACTER(64+H9)<br />Nombre columna:      =CARACTER(64+H9)\&":"\&CARACTER(64+H9)<br />CONTARA+INDIRECTO:   =CONTARA(INDIRECTO(CARACTER(64+COINCIDIR(H2;A:A;0))\&":"\&CARACTER(64+COINCIDIR(H2;A:A;0))))-1<br /><br />**Fórmula final para pegar en Validación de datos → Origen:<br />**=DESREF(A1;1;COINCIDIR(H2;1:1;0)-1;CONTARA(INDIRECTO(CARACTER(64+H9)\&":"\&CARACTER(64+H9)))-1|
|-|

|**Argumento DESREF**|**Valor**|**Que hace**|
|-|-|-|
|Referencia inicial|**A1**|Arranca desde A1|
|Desviación filas|**1**|Salta el encabezado|
|Desviación columnas|**COINCIDIR(H2;1:1;0)-1**|Va la columna correcta|
|Cantidad filas|**CONTARA(INDIRECTO(...))-1**|Alto dinámico sin encabezado|
|Cantidad columnas|**1**|Solo 1 columna|



**Duda, este te devuelve la cantidad de registros , pero quen te devulve los valores? desref?**

Sí, exacto. Cada uno hace una cosa distinta:



|**Funcion**|**Que hace**|
|-|-|
|**CONTARA(INDIRECTO(...))**|Te dice **cuántas filas** tiene el rango|
|**DESREF**|Te devuelve **los valores** de ese rango|



**CONTARA** solo le dice a **DESREF** el tamaño que debe tener. El que realmente entrega los datos al desplegable es **DESREF.**

















































































###### **228: Buscar la intersección de Dos desplegables en Excel**



1. Primero tenemos que poner nombre de rango: Seleccionamos B2:G8 -> vamos a **formulas -> Crear desde la selección ->**

**Check Fila Superior**

**Check Columna Izquierda**



**Nota:** Conviene hacerlo cuando tenemos encabezado en columna y en fila



1. **Lista desplegable con Persona D15:**

Datos -> Validación de datos -> =$B$3:$B$8



1. **Lista desplegable con Datos E15:**

Datos -> Validación de datos -> =$C$2:$G$2



Ahora una formula que haga coincidir los datos con otros:

**=INDIRECTO(D15) INDIRECTO(E15)**





**Agregar una dificultad mas:**

**Agregar apellido a B3:B8**



Vamos otra vez a **Formulas -> crear desde la aplicación**

**Check Fila Superior**

**Check Columna Izquierda**



El separador para el apellido es \_



**=INDIRECTO(SUSTITUIR(D15;" ";"\_")) INDIRECTO(SUSTITUIR(E15;" ";"\_"))**



Hacemos eso para reemplazar el espacio en blanco por el \_ (ya que al momento de repetir el proceso los separadores en blanco el excel lo separod por defecto con el "\_")





|**\[INTERSECCION-DESPLEGABLES]:** Obtener el valor de intersección entre dos desplegables (persona y atributo) usando nombres de rango + INDIRECTO con espacio entre referencias.<br /><br />Estructura:<br />- Rango de datos: **B2:G8** con encabezados en fila y columna<br />- Desplegable 1 → Persona (D15)<br />- Desplegable 2 → Atributo (E15)<br /><br />\*\*Paso 1 — Crear nombres de rango:<br /><br />\*\*Seleccionar B2:G8<br />Fórmulas → Crear desde la selección<br />✅ Fila superior<br />✅ Columna izquierda<br /><br /><br />\*\*Desplegable Persona (D15):<br />\*\*Datos → Validación de datos<br />Permitir: Lista<br />Origen: =$B$3:$B$8<br /><br />\*\*Desplegable Datos (E15):<br />\*\*Datos → Validación de datos<br />Permitir: Lista<br />Origen: =$C$2:$G$2<br /><br />**Fórmula sin apellidos:<br />**=INDIRECTO(D15) INDIRECTO(E15)<br /><br />El **espacio** entre los dos INDIRECTO es el operador de intersección de Excel.<br /><br />**Si hay apellidos (espacios en el nombre):**  Repetir Paso 1 → Excel reemplaza espacios por \_ automáticamente en los nombres de rango.<br /><br />Fórmula ajustada:<br />=INDIRECTO(SUSTITUIR(D15;" ";"\_")) INDIRECTO(SUSTITUIR(E15;" ";"\_"))<br />SUSTITUIR reemplaza el espacio del desplegable por \_ para que coincida con el nombre de rango que Excel generó.<br /><br />\*\*Flujo:<br />\*\*D15 = "Mariana López" → SUSTITUIR → "Mariana\_López"<br />E15 = "Nacionalidad"  → SUSTITUIR → "Nacionalidad"<br />INDIRECTO encuentra ambos rangos → devuelve intersección|
|-|
||









































###### **229: Desplegables Dependientes con Origen Encolumnado en Excel**



1. **I7: validación de datos -> lista -> =$A$2:$A$243**



En J7: =BUSCARV(I7;A:B;2;FALSO)



=coincidir(J7;D:D;0) ---- Fila donde comienza país

=contar.si(D:D;J7) ------ Cantidad de Estados



**En ESTADO: =DESREF($D$1;COINCIDIR($J$7;$D:$D;0)-1;1;CONTAR.SI($D:$D;$J$7);1)**

**En Clave de Estado:** =BUSCARV(I11;E:F;2;FALSO)







**\[DESPLEGABLES-ENCOLUMNADOS]:** Desplegables dependientes donde los datos del segundo desplegable están todos en una misma columna (no en columnas separadas), usando DESREF + COINCIDIR + CONTAR.SI para construir el rango dinámico.



**Estructura:**

* Columna A → países
* Columna B → clave país
* Columna D → claves de estados (encolumnadas)
* Columna E → nombres de estados
* Columna F → clave de estado





**Desplegable País (I7):**

Datos → Validación de datos

Permitir: Lista

Origen: =$A$2:$A$243



**Clave País (J7):**

=BUSCARV(I7;A:B;2;FALSO)



**Fórmulas intermedias:**

=COINCIDIR(J7;D:D;0)      → Fila donde comienza el país

=CONTAR.SI(D:D;J7)        → Cantidad de estados de ese país



**Desplegable Estado (I11) — fórmula en Origen:**

=DESREF($D$1;COINCIDIR($J$7;$D:$D;0)-1;1;CONTAR.SI($D:$D;$J$7);1)



|**Argumento DESREF**|**Valor**|**Que hace**|
|-|-|-|
|Referencia|**$D$1**|Arranca en D1|
|Filas|**COINCIDIR()-1**|Baja hasta la primera fila del país|
|Columnas|**1**|Se mueve a columna E (nombres)|
|Alto|**CONTAR.SI()**|Abarca todos los estados del país|
|Ancho|**1**|Solo 1 columna|





**Clave Estado:**

=BUSCARV(I11;E:F;2;FALSO)



**Flujo:**

País elegido →

COINCIDIR encuentra fila inicio →

CONTAR.SI cuenta cuántos estados →

DESREF construye rango exacto →

Desplegable muestra solo esos estados















































###### **230: BUSCARV que Omite Acentos en Excel**



Excel no tiene una función para ser insensible a los acentos.

En vez de eso buscar una forma creativa de resolverlo



Para eso insertamos nuevo CTROL + + en Column B

í



Sustituir nos da la posibilidad de anidarlo:

=SUSTITUIR(SUSTITUIR(SUSTITUIR(SUSTITUIR(SUSTITUIR(SUSTITUIR(SUSTITUIR(SUSTITUIR(SUSTITUIR(SUSTITUIR(A2;"á";"a");"é";"e");"í";"i");"ó";"o");"ú";"u");"Á";"A");"É";"E");"Í";"I");"Ó";"O");"Ú";"U")



Para considerar error y si da error hacer otra búsqueda:
=SI.ERROR(BUSCARV(E8;A2:C5;3;FALSO);BUSCARV(E8;B2:C5;2;FALSO))



\------------------

**\[BUSCARV-SIN-ACENTOS]:** BUSCARV que funciona independientemente de si el usuario escribe con o sin acento, usando columna auxiliar con SUSTITUIR anidado + SI.ERROR.



**Por qué es necesario:**

Excel no tiene función nativa para ignorar acentos — está pensado para angloparlantes.



**Paso 1 — Insertar columna auxiliar (B):**

Ctrl + +  en columna B para insertar columna nueva



**Paso 2 — Fórmula SUSTITUIR anidada en B2:**

Reemplaza todas las vocales acentuadas (mayúsculas y minúsculas):

=SUSTITUIR(SUSTITUIR(SUSTITUIR(SUSTITUIR(SUSTITUIR(SUSTITUIR(SUSTITUIR(SUSTITUIR(SUSTITUIR(SUSTITUIR(A2;"á";"a");"é";"e");"í";"i");"ó";"o");"ú";"u");"Á";"A");"É";"E");"Í";"I");"Ó";"O");"Ú";"U")

Arrastrar hacia abajo → ocultar columna B.



**Paso 3 — BUSCARV con SI.ERROR:**

=SI.ERROR(BUSCARV(E8;A2:C5;3;FALSO);BUSCARV(E8;B2:C5;2;FALSO))



**Flujo:**

Busca en columna A (con acentos)

&#x20;       │

&#x20;       ├── Encuentra → devuelve resultado ✅

&#x20;       │

&#x20;       └── Error → busca en columna B (sin acentos) ✅

**Clave:** la columna B actúa como diccionario sin acentos, oculta al usuario pero disponible para la búsqueda.































































###### **231: BUSCARV para Fila Completa en Excel**



**ID**

**Nombre:** =BUSCARV($H$2;$A$1:$F$8;2;0)

**Apellido:** =BUSCARV($H$2;$A$1:$F$8;3;0)

**Edad:** =BUSCARV($H$2;$A$1:$F$8;4;0)

**Ocupación:** =BUSCARV($H$2;$A$1:$F$8;5;0)

**Sueldo:** =BUSCARV($H$2;$A$1:$F$8;6;0)



El texto completo:

=BUSCARV($H$2;$A$1:$F$8;2;0)\&" "\&BUSCARV($H$2;$A$1:$F$8;3;0)\&" tiene "\&BUSCARV($H$2;$A$1:$F$8;4;0)\&" años, su puesto es "\&BUSCARV($H$2;$A$1:$F$8;5;0)\&" y tiene un sueldo de  $"\&BUSCARV($H$2;$A$1:$F$8;6;0)



|**\[BUSCARV-FILA-COMPLETA]:** Obtener todos los datos de una fila usando BUSCARV, de dos formas: celdas separadas o texto concatenado.<br /><br />**Estructura:<br />**- Columna A → ID<br />- Columnas B-F → Nombre, Apellido, Edad, Ocupación, Sueldo<br />- H2 → celda donde se ingresa el ID a buscar<br /><br />**Forma 1 — Celdas separadas:<br />**Nombre:    =BUSCARV($H$2;$A$1:$F$8;2;0)<br />Apellido:  =BUSCARV($H$2;$A$1:$F$8;3;0)<br />Edad:      =BUSCARV($H$2;$A$1:$F$8;4;0)<br />Ocupación: =BUSCARV($H$2;$A$1:$F$8;5;0)<br />Sueldo:    =BUSCARV($H$2;$A$1:$F$8;6;0)<br /><br />Solo cambia el número de columna (2→6). El $ fija valor buscado y matriz para poder arrastrar.<br /><br />**Forma 2 — Texto concatenado:<br />**=BUSCARV($H$2;$A$1:$F$8;2;0)\&" "\&BUSCARV($H$2;$A$1:$F$8;3;0)\&" tiene "\&BUSCARV($H$2;$A$1:$F$8;4;0)\&" años, su puesto es "\&BUSCARV($H$2;$A$1:$F$8;5;0)\&" y tiene un sueldo de $"\&BUSCARV($H$2;$A$1:$F$8;6;0)<br /><br />**Resultado:<br />**"Ana Jiménez tiene 56 años, su puesto es Cocinera y tiene un sueldo de $1800"<br /><br />Clave: **$H$2** y **$A$1:$F$8** en absoluto para que no se muevan al arrastrar o concatenar.|
|-|







































