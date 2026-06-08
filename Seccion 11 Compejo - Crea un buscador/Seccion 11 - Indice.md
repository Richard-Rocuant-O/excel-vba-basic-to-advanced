###### **132. META DEL DIA:**

Excel dispone de 3 funciones para buscar.

1. BUSCARV = Verticualmente
2. BUSCARH = Horizontalmente
3. BUSCARX = En todas direcciones

###### 

###### **133. BUSCARV**

Buscarv (valor buscado, matriz tabla, indicador columnas, intervalo (opcional)).

=BUSCARV(C14;B5:E11;4;0)



###### **134. BUSCARH**

=BUSCARH(C10;B3:I6;3;0)



###### **135. BUSCARX (Excel 2021/365)**

=BUSCARX(C11;B3:B9;E3:E9)

=BUSCARX(C13;E3:E9;C3:C9)

=BUSCARX(C10;C3:I3;C5:I5)



###### **136. BUSCARX con Matrices Desbordadas (Excel 2021/365)**

=BUSCARX(C11;B3:B9;C3:D9)



###### **137. BUSCARX con Argumentos Opcionales (Excel 2021/365)**

Resumen  Argumentos obligatorios de BUSCARX:

* valor\_buscado
* matriz\_buscada
* matriz\_devuelta



**NUEVO:**

1. **Si\_no\_se\_encuenta**
2. 

**BUSCARX reemplaza a la función SI ERROR**

=BUSCARX(C11;B3:B9;E3:E9;"Valor no encontrado")



**2. Modo de coincidencia**

=BUSCARX($C$11;$B$3:$B$9;$E$3:$E$9;"Valor no encontrado";1)

=BUSCARX($C$11;$B$3:$B$9;$E$3:$E$9;"Valor no encontrado";-1)

=BUSCARX(E13;D3:D9;C3:D9;"No existe";2)



**3. Modo de búsqueda**

=BUSCARX(C19;C3:C9;C3:D9;"No existe";0;1)

=BUSCARX(C19;C3:C9;C3:D9;"No existe";0;-1)





###### **138. BUSCARX con Fórmulas Anidadas (Excel 2021/365)**



\*\*h6# (numeral):\*\*Es todo lo que desboara de esa celda



**Primera formula:**

=BUSCARX(B3;B5:F5;B6:F11)

=BUSCARX(C3;A6:A11;H6#)



**Segunda formula (optima)**

=BUSCARX(C3;A6:A11;BUSCARX(B3;B5:F5;B6:F11))



###### **139. Sumar Usando dos Fórmulas BUSCARX (Excel 2021/365)**

=SUMA(BUSCARX(F2;B3:B14;C3:C14):BUSCARX(F3;B3:B14;C3:C14))



###### **140. Errores Comunes en las Búsquedas**



Para quitar los espacios: =ESPACIOS(D4:D10)

'3





###### **141. BUSCARV hacia la Izquierda**

=ELEGIR({1\\3};"vaca";"loro";"perro")



=BUSCARV(G2;ELEGIR({1\\2};D3:D5;B3:B5);2;0)



\---

La fórmula es:

|=BUSCARV(G2; ELEGIR({1\\2}; D3:D5; B3:B5); 2; 0)|
|-|



El truco está en ELEGIR({1\\2}) que construye una tabla virtual de 2 columnas:



|Columna 1 (D3:D5)|Columna 2 (B3:B5)|
|-|-|
|Dario|Ford|
|Mariana|Fiat|
|Carlos|Renault|



Entonces BUSCARV busca "Mariana" en la columna 1 (Propietarios) → la encuentra → devuelve la **columna 2** (Marca) → **Fiat** ✅



**¿Por qué usar esto?**

Recuerdas que BUSCARV solo busca hacia la derecha. Propietario está en columna D y Marca en columna B, o sea Marca está a la izquierda.

ELEGIR reordena las columnas virtualmente poniendo Propietario primero y Marca segundo, permitiéndole a BUSCARV buscar hacia la izquierda sin usar BUSCARX.



###### **142. Buscar hacia la Izquierda sin BUSCARV ni X**

**Coincidir:** Devuelve el numero de orden de un elemento en una lista.

**Índice:** Devuelve un valor ubicado en la intersección de una fila y una columna.



**COINCIDIR =COINCIDIR(G3;E3:E9)**

* Busca "AMC" (G3) en la columna Cadena/Streaming (E3:E9)
* **No devuelve el valor,** devuelve la **posición** donde lo encontró
* AMC está en la fila 4 → devuelve **4**



**INDICE =INDICE(B3:E9;5;2)**

* Va directo a una celda por coordenadas dentro de un rango
* B3:E9 → la tabla completa
* 5 → fila 5 de ese rango (The Handmaid's Tale)
* 2 → columna 2 de ese rango (Protagonista)
* Devuelve → Elisabeth Moss



**Juntos: =INDICE(B3:E9; COINCIDIR(G3;E3:E9); 2)**

* COINCIDIR encuentra en qué fila está "AMC" → posición 4
* INDICE va a la fila 4, columna 2 de la tabla → Bob Odenkirk



Es exactamente lo mismo que BUSCARX pero más antiguo. De hecho BUSCARX internamente (virtual) hace esto mismo, por eso se dice que INDICE+COINCIDIR fue el "BUSCARX antes de que existiera BUSCARX".







###### **143. Búsquedas con Datos Parciales: buscarv**



1. Mientras mas precisa sea la búsqueda, mas posibilidades de dar con el resultado tendrás
2. Excel siempre se quedara con el primer resultado que encuentre **(Si quieres que los resultaso vean mas de posibles, entonces avanzar a BUSQUEDAS SIMPLES CON RESULTADOS MULTIPLES)**
3. Solo funciona con TEXTO
4. Texto consecutivo



Acá el truco es buscar con **datos parciales** usando comodines `\\\\\\\*`.



**La fórmula:**

|=BUSCARV("\*"\&H2\&"\*";B3:E12;2;0)|
|-|



* \*\*"\*"\&H2\&"\*"\*\*→ envuelve el texto de H2 entre asteriscos

\- **\*** significa **"cualquier cosa antes/después"**

\- O sea si H2 = "ORM" → busca ORM → encuentra **"Norma"** porque contiene "orm"



\---

**La de abajo:**

|=BUSCARV("\*"\&"san"\&"\*";B3:E12;2;0)|
|-|

* Busca cualquier nombre que contenga "san"
* Encuentra "Sandra" → devuelve columna 2 → Pinno



**Resumen:** los **\*** son comodines que dicen "no me importa qué hay antes o después, solo que contenga esto". Útil cuando no sabes el texto exacto, solo una parte.





###### **144. Búsquedas con Ingresos Múltiples: buscarv**

**El \& para concatenar (columna D):**

|=B3\&C3|
|-|



Une Nombre + Apellido en una sola celda → "GerardoFuentes"

* Se usa para crear una clave única de búsqueda combinando dos columnas



**Fórmula Año (H7):**

|=BUSCARV(H3\&H4;D3:E12;2;0)|
|-|

* Busca "Mario" + "" (apellido vacío) → "Mario" en la columna D
* Devuelve el año → **1980**
* El \& junta Nombre y Apellido para buscar con **dos criterios a la vez**



**-----**

**Fórmula Año con validación (H8):**

|=SI(O(ESBLANCO(H3);ESBLANCO(H4));"";BUSCARV(H3\&H4;D3:E12;2;0))|
|-|



ESBLANCO(H3) → detecta si Nombre está vacío

* ESBLANCO(H4) → detecta si Apellido está vacío
* O(...) → si cualquiera de los dos está vacío
* Si alguno está vacío → devuelve "" (celda en blanco, sin error)
* Si ambos tienen valor → ejecuta el BUSCARV normalmente



**¿Por qué?** Para evitar que aparezca #N/D cuando el usuario aún no escribió nada.



###### **145. Búsquedas con Ingresos Múltiples + Fórmula Matricial**

**Fórmula:**

|=INDICE(A2:F15; COINCIDIR(I3\&I4; A2:A15\&B2:B15; 0); 6)|
|-|

**-----**

**COINCIDIR (adentro):**



* **I3\&I4** → junta "Dalia"+"Lemos" → busca "DaliaLemos"
* **A2:A15\&B2:B15** → (parte matricial) concatena toda la columna Nombre con toda la columna Apellido de golpe → genera lista "LuisSierra", "JuliánDuque"... "DaliaLemos"...

Encuentra "DaliaLemos" en posición 7



**INDICE (afuera):**

* **A2:F15** → tabla completa
* **7** → fila 7 (resultado del COINCIDIR)
* **6** → columna 6 (ID Empleado)
* Devuelve → **1067** ✅



**¿Por qué dos criterios (Nombre + Apellido)?**

Porque hay 3 "Amalia" en la tabla. Solo con el nombre devolvería la primera. Con Nombre+Apellido la búsqueda es única y precisa.







###### **146. Búsquedas con Resultados Múltiples (Alternativa 1)**

###### 

\---

###### **La fórmula es 1:**

|**=K.ESIMO.MENOR(SI($A$2:$A$17=$F$1;FILA($A$2:$A$17));FILA(A1))**|
|-|

De adentro hacia afuera:

**1. SI matricial:**

|SI($A$2:$A$17=$F$1; FILA($A$2:$A$17))|
|-|

Recorre toda la columna A y genera una lista:

|FALSO, FALSO, FALSO, FALSO, FALSO, FALSO, FALSO, FALSO, FALSO, FALSO, 11, FALSO...|
|-|

Donde encuentra "Soledad" → devuelve el número de fila real. Donde no → FALSO.

**---------------------------------------------------------------------------**

**2. K.ESIMO.MENOR:**

|K.ESIMO.MENOR(\[lista]; FILA(A1))|
|-|



Ignora los FALSO y saca solo los números

* FILA(A1) en F2 = 1 → saca el **1er menor → 2**
* FILA(A1) en F3 = 2 → saca el **2do menor → 11**



Soledad está en filas 2 y 11 ✅

**Resumen:** la fórmula va encontrando una por una las filas donde aparece "Soledad", para que después INDICE pueda ir a buscar cada calificación por separado.



\---

###### **La Fórmula 2:**

|=INDICE($C$2:$C$17;K.ESIMO.MENOR(SI($A$2:$A$17=$F$1;FILA($A$2:$A$17));FILA(A1))-1)|
|-|



**Paso 1 - SI matricial:**

|SI($A$2:$A$17=$F$1; FILA($A$2:$A$17))|
|-|

Recorre toda la columna A buscando "Martín" → genera lista:

|FALSO, 3, FALSO, FALSO, FALSO, FALSO, 8, FALSO...|
|-|

Donde encuentra "Martín" → devuelve su fila real. Resto → FALSO.



**Paso 2 - K.ESIMO.MENOR:**

|K.ESIMO.MENOR(\[lista]; FILA(A1))|
|-|

* Ignora los FALSO, trabaja solo con 3 y 8
* **FILA(A1)** = 1 → devuelve el **1er menor** → 3
* Al arrastrar abajo **FILA(A2)** = 2 → devuelve 8



**Paso 3 - -1:**

|3 - 1 = 2<br />8 - 1 = 7|
|-|

Convierte fila de Excel a posición dentro del rango C2:C17.



**Paso 4 - INDICE:**

|INDICE($C$2:$C$17; 2) → 8,90 ✅<br />INDICE($C$2:$C$17; 7) → 4,90 ✅|
|-|



Va a la posición correspondiente y devuelve la calificación de Martín.



\---

###### **La Fórmula 3:**

Envuelves toda la fórmula con SI.ERROR así:

|=SI.ERROR(INDICE($C$2:$C$17;K.ESIMO.MENOR(SI($A$2:$A$17=$F$1;FILA($A$2:$A$17));FILA(A1))-1);"")|
|-|

SI.ERROR va afuera de todo. Si la fórmula devuelve error (#¡NUM! cuando ya no hay más resultados) → muestra celda vacía "" en vez del error.

Confirma con Ctrl+Shift+Enter.



**¿por que se pulsa Ctrl+Shift+Enter.?:**

Porque es una formula matricial. Sin eso Excel la trata como formula normal y no procesa el rango completo de una vez.



Con **Ctrl+Shift+Enter** Excel entiende que debe procesar $A$2:$A$17 como un array completo y aparecen las llaves {} automáticamente.





###### **147. Búsquedas con Resultados Múltiples (Alternativa 2)**



Acá hay un enfoque completamente distinto al anterior. En vez de INDICE+K.ESIMO.MENOR, usa **CONTAR.SI + BUSCARV.**

**-------------------**

**Columna A - clave única:**

|=B2\&CONTAR.SI($B$1:B2;B2)|
|-|

* Concatena el nombre con un contador de cuántas veces apareció hasta esa fila
* Resultado: "Sebastián1", "Lola1", "Sebastián2"...
* Así cada registro queda único aunque el nombre se repita

**------------------**

**Columna G - resultado:**

|=SI.ERROR(BUSCARV($G$1\&H2;$A$2:$D$17;4;0);"")|
|-|

* $G$1\&H2 → junta "Sebastián" + 1 → busca "Sebastián1"
* Lo busca en columna A (las claves únicas)
* Devuelve columna 4 → Calificación
* H2 es el contador (1, 2, 3...) que va incrementando al arrastrar
* SI.ERROR → si no hay más resultados → celda vacía





**Ventaja vs método anterior:** no necesita Ctrl+Shift+Enter ni fórmulas matriciales. Es más simple pero requiere crear la columna auxiliar A.





###### **148. Búsquedas con Resultados Múltiples (Excel 365)**



**1. UNICOS**

|=UNICOS(B3:B11;FALSO;FALSO)|
|-|



Devuelve valores sin repetir de un rango

* 1er FALSO → busca por filas (no columnas)
* 2do FALSO → devuelve todos los valores que aparecen al menos una vez
* 2do VERDADERO → devuelve solo los que aparecen exactamente una vez



**2. ORDENAR**

|=ORDENAR(B3:E11;3;-1)|
|-|



Ordena la tabla completa

* 3 → ordena por la columna 3 (CANT. IMPRESIONES)
* \-1 → descendente (mayor a menor)



**3. ORDENARPOR**

|=ORDENARPOR(B3:E11;C3:C11;1;B3:B11;1)|
|-|



Ordena por múltiples criterios

* Primero por Fotocopiadora (C) ascendente
* Luego por Nombre (B) ascendente



**4. ORDENAR + UNICOS**

|=ORDENAR(UNICOS(B3:B11;FALSO;FALSO);1;1)|
|-|



Primero UNICOS saca los nombres sin repetir

* Luego ORDENAR los ordena alfabéticamente



**5. FILTRAR**

|=FILTRAR(B3:B11;C3:C11=D13;"No hay nada")|
|-|



Filtra nombres donde Fotocopiadora = "Máquina 1"

* Si no encuentra nada → muestra "No hay nada"



**6. FILTRAR con 2 criterios**

|=FILTRAR(B3:E11;(C3:C11=D13)\*(E3:E11>E13);"No hay nada")|
|-|



\* entre condiciones = AND (ambas deben cumplirse)

* Filtra donde Máquina = D13 Y Costo > E13
* Con + sería OR (cualquiera de las dos)



**7. ORDENAR + FILTRAR**

|=ORDENAR(FILTRAR(B3:E11;(C3:C11=D13)+(E3:E11>E13);"No hay nada");4;1;FALSO)|
|-|

* Filtra con criterio OR (+)
* Luego ordena el resultado por columna 4 (Costo) ascendente







###### **149. Búsquedas con Columnas Cambiantes**



Acá se muestra la diferencia entre BUSCARV y BUSCARX para el mismo problema, buscando el Simple Past de "Hacer".

**----------**



**BUSCARV con COINCIDIR (G5):**

|=BUSCARV(F3;A2:D119;COINCIDIR("Simple Past";1:1;0);0)|
|-|



Busca "Hacer" en la tabla A2:D119

* COINCIDIR("Simple Past";1:1;0) → busca "Simple Past" en la fila 1 → devuelve posición **3**
* BUSCARV usa ese 3 como número de columna → devuelve **did ✅**
* **Ventaja:** no hardcodeas el número de columna, lo detecta automáticamente por el nombre del encabezado



**----------**



**BUSCARX (G7):**

|=BUSCARX(F3;A:A;C:C)|
|-|



Busca "Hacer" en toda la columna A

* Devuelve el valor correspondiente de columna C (Simple Past)
* Devuelve **did ✅**
* **Mucho más simple** → referencia directamente las columnas sin necesitar número ni COINCIDIR





**Conclusión:** ambos devuelven lo mismo pero BUSCARX es más limpio y directo. El BUSCARV+COINCIDIR es útil cuando la columna de retorno puede cambiar de posición.





**---------------**



###### **PREGUNTA 1: Matriz desbordada**

**Matriz desbordada** = una fórmula que devuelve **múltiples resultados** y los "derrama" automáticamente en las celdas de abajo/al lado.

**Ejemplo:**

|=UNICOS(B3:B11)|
|-|

La escribes en G3 y sola ocupa G3, G4, G5, G6... con todos los resultados. No necesitas arrastrar.

Funciones que desbordan: UNICOS, ORDENAR, FILTRAR, BUSCARX cuando devuelve varios valores.

