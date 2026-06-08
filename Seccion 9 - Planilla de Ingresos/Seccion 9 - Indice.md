### **105. Referencias a Valores de Otras Hojas:**

* Vista -> Organizar todo -> Opciones de ventana (check ventanas del libro activo)



### **106. Tipos de Información en Excel**

**3 Tipos de Información**

**3.1 Fija** (títulos, campos)

**3.2 Dinamica** (el usuario lo va modificando o eliminado: ejm: horas de horario ingreso o salida)

**3.3 Calculada:** Las formulas que ingresas en celdas. se cambian de forma indirecta





**107. Planilla 1: Crear desde Cero**

### **108. Planilla 2: Importar desde Otro Libro**

**.** Click derecho en hoja 1 -> click en "mover o copiar" -> seleccionar el excel que tenemos abierto en ese momento para mover y copiarlo-



### **109. Preparar Imágenes para el Fondo**

Consideracines

* La imagen de fondo no se imprime con el libro
* Excel no se especializa en edición de imagenenes, lo recomendable es usar programa externo para eso
* la imagen se repite como un damero



Disposición de pagina -> Fondo

### **110. Planilla 3: Crear desde una Imagen**



**Resolución:** 1880 x 760



### **111. El Tiempo en Excel:**



**Numero (Sin decimales):** Excel siempre empieza a contabilizar a partir de 0/0/1900.

**Numero (5 dicemales):** 

* 1 = 24 horas
* 0,5 = 12 horas
* 0,25 = 6 horas
* 0,0416 = 1 hora

Se enseña como excel calcula el tiempo y como puedes dar formato al tiempo



### **112. Dar Formato a Celdas que Contienen Tiempo - Parte 1**

**Formato de fechas:** dddd dd "de" mmmm "de" yyyy.

Click en datos -> Validación de datos:

|**Permitir**|Fecha|
|-|-|
|**Datos**|Mayor o igual que|
|**Fecha Inicial**|=HOY()|



**Por defecto Excel da formato a la hora como HH:MM.**



**-**

**Se puede establecer un limite de horas.**

|**Permitir**|Fecha|
|-|-|
|**Datos**|Mayor o igual que|
|**Fecha Inicial**|09:00|
|**Hora final**|23:00|





**IMPORTANTE: para ver todas las validaciones de datos si no se donde esta**

R: Inicio → Buscar y seleccionar → Validación de datos



### **113. Dar Formato a Celdas que Contienen Tiempo - Parte 2:**



Política de validación de horarios:



Columna "Desde" (C): Solo acepta horas entre 9:00:00 y 23:00:00

Columna "Hasta" (D): Solo acepta horas entre la hora "Desde" del mismo turno y 23:00:00 → usa =C7 como hora inicial para que el turno siguiente siempre empiece después del anterior

La regla encadenada es:

|Turno 1 Desde → mínimo 9:00<br />Turno 1 Hasta → mínimo =C7 (hora desde del turno 1)<br />Turno 2 Desde → mínimo =D7 (hora hasta del turno 1)<br />Turno 2 Hasta → mínimo =C8 (hora desde del turno 2)<br />Turno 3 Desde → mínimo =D8<br />...y así sucesivamente|
|-|



Básicamente garantiza que ningún turno se superponga con el anterior usando referencias dinámicas en la validación de datos.



### **114. Pruebas Lógicas:**

* =SI(B7>100;"Correcto";"Incorrecto")

=SI(I7>100;"Correcto";SI(I7>=50;"Esta entre 50 y 100";"Es menor a 50"))



### **115. Cálculos con Horas en Excel:**

* =REDOND.MULT(I7;"00:10")
* =MULTIPLO.SUPERIOR.MAT(I7;"00:10")
* =SI(HORA(I8)<1;MULTIPLO.SUPERIOR.MAT(I8;"01:00");MULTIPLO.SUPERIOR.MAT(I8;"00:10"))





**REDOND.MULT** → =REDOND.MULT(I7;"00:10")

Redondea al múltiplo de 10 minutos más cercano (hacia abajo o arriba según el valor).



**MULTIPLO.SUPERIOR.MAT** → =MULTIPLO.SUPERIOR.MAT(I7;"00:10")

Redondea siempre **hacia arriba** al múltiplo de 10 minutos más cercano. Nunca da menos que el valor original.



**Final → =SI(HORA(I7)<1;MULTIPLO.SUPERIOR.MAT(I7;"01:00");MULTIPLO.SUPERIOR.MAT(I7;"00:10"))**

Si la hora es menor a 1 hora → redondea hacia arriba a la hora completa más cercana. Si es mayor a 1 hora → redondea hacia arriba a los 10 minutos más cercanos.



La diferencia clave entre REDOND.MULT y MULTIPLO.SUPERIOR.MAT:

**REDOND.MULT(1:31)** → 1:30 (puede bajar)

**MULTIPLO.SUPERIOR.MAT(1:31)** → 1:40 (siempre sube)





### **116. Sumar Horas en Excel:**

**Formato de celdas personalizadas: \[hh]:mm**

**Importante los corchetes porque te suma horas absolutas, asi puedes sumar 11 hrs + 20 hrs y te daría 31 horas (en vez de que se sumen por 01/01/1900 07:10**



### **IMPORTANTE: 117. Transformar el Valor Tiempo en Valor Moneda:**

* =HORA(J7)
* =MINUTO(J7)/10
* =(K7\*'Lista de Precios'!$C$5+Ingreso!L7\*'Lista de Precios'!$E$5)\*G7



|=HORA(J7) → extrae solo las horas de un valor tiempo. Ejemplo: de 1:30 devuelve 1<br /><br />=MINUTO(J7)/10 → extrae los minutos y los divide en bloques de 10. Ejemplo: de 1:30 devuelve 3 (porque 30/10=3)<br /><br />TOTAL → =(K7\*'Lista de Precios'!$C$5+Ingreso!L7\*'Lista de Precios'!$E$5)\*G7<br /><br />Descomponiendo:<br /><br />K7 → Horas del turno<br />'Lista de Precios'!$C$5 → $100 precio por hora Diurno<br />L7 → Minutos en bloques de 10<br />'Lista de Precios'!$E$5 → $15 precio por bloque de 10 min (Hora Fracción)<br />G7 → Personas del turno<br />La fórmula calcula: (horas × $100 + bloques10min × $15) × personas<br /><br />Ejemplo Turno 1: (1 × 100 + 3 × 15) × 10 = $1.450 ✅<br />|
|-|





### **118. Aplicar Formato Condicional a la Planilla:**

\[Se enseño li mismo casi que Sección 7]



### **119. Calcular Valor Condicional Extra:**



|24 horas = 1 dia<br />12 horas = 0.5 dia<br />18 horas = 0.75 dia|
|-|



=SI(C7>0,75;((HORA(J7)\*'Lista de Precios'!$D$5)+(MINUTO(J7)/10\*'Lista de Precios'!$F$5))\*G7;0)

=SI(Ingreso!L7>0;"Si";"No")



|Veo 3 fórmulas nuevas para documentar:<br />**Extra Horas Luz (L7):** =SI(C7>0,75;((HORA(J7)\*'Lista de Precios'!$D$5)+(MINUTO(J7)/10\*'Lista de Precios'!$F$5))\*G7;0)<br />\- Si el turno empieza después de las 18:00 (0,75 del día) → calcula el costo nocturno<br />\- $D$5 → $8 precio Nocturno por hora<br />\- $F$5 → $1,50 IUZ Fracción por bloque de 10 min<br />\- Si no es nocturno → devuelve 0<br />------<br />**Extra Horas Luz Resumen (C5):** =SI(Ingreso!L7>0;"Si";"No")<br />\- Si la columna L de Ingreso tiene un valor mayor a 0 → "Si" (tiene cargo nocturno)<br />\- Si no → "No"<br />---<br />Horas Base Resumen (C4):<br />Toma directamente el valor Final de la hoja Ingreso → muestra las horas redondeadas de cada turno en el resumen.|
|-|

### 



**120. Listas Desplegables en Excel**

Validación de datos -> Permitir: Lista -> Origen: seleccionar los campos que nos interesan que aparezcan en nuestra lista





|**Datos → Validación de datos → Permitir: Lista → Origen: seleccionar rango.**<br /><br />**Datos → Validación de datos → Permitir: Lista → Origen: seleccionar rango**<br />El origen puede ser un rango de otra hoja (**='Lista de Precios'!$C$6:$F$6**) o valores manuales separados por punto y coma (**No;Básico;Confort;Premium**).<br />**Aplicación en el proyecto:** Las columnas Vestuario y Refrigerio de la hoja Ingreso usan listas desplegables con origen en Lista de Precios, así el usuario solo selecciona y no escribe a mano.<br />--------<br />**Fórmulas generadas a partir de las listas (hoja Resumen):**<br />**Vestuario Resumen (C6):**<br />**=SI(Ingreso!E7='Lista de Precios'!$C$6;"N";SI(Ingreso!E7='Lista de Precios'!$D$6;"B";SI(Ingreso!E7='Lista de Precios'!$E$6;"C";SI(Ingreso!E7='Lista de Precios'!$F$6;"P";""))))**<br />\- Compara el valor seleccionado en Ingreso contra los encabezados de Lista de Precios → devuelve la inicial<br />\- N=No($0) / B=Básico($30) / C=Confort($60) / P=Premium($120)<br />\- Mejor práctica: referenciar la celda del encabezado en vez de escribir el texto. Si cambia el nombre, la fórmula se actualiza sola.<br /><br />**Refrigerio Resumen (C7):**<br />**=SI(Ingreso!F7='Lista de Precios'!$C$8;"N";SI(Ingreso!F7='Lista de Precios'!$D$8;"M";SI(Ingreso!F7='Lista de Precios'!$E$8;"B";SI(Ingreso!F7='Lista de Precios'!$F$8;"A";SI(Ingreso!F7='Lista de Precios'!$G$8;"C";"")))))**<br />\- N=No($0) / M=Mínimo($90) / B=Básico($110) / A=Abundante($130) / C=Completo($185)<br /><br />**Costo Vestuario en Ingreso (col N):**<br />**=SI(E7='Lista de Precios'!$C$6;'Lista de Precios'!$C$7;SI(E7='Lista de Precios'!$D$6;'Lista de Precios'!$D$7;SI(E7='Lista de Precios'!$E$6;'Lista de Precios'!$E$7;SI(E7='Lista de Precios'!$F$6;'Lista de Precios'!$F$7;0))))\*G7<br />**- Compara tipo de vestuario → trae precio desde Lista de Precios → multiplica por personas (G7)<br /><br />**Costo Refrigerio en Ingreso (col O):**<br />**=SI(F7='Lista de Precios'!$C$8;'Lista de Precios'!$C$9;SI(F7='Lista de Precios'!$D$8;'Lista de Precios'!$D$9;SI(F7='Lista de Precios'!$E$8;'Lista de Precios'!$E$9;SI(F7='Lista de Precios'!$F$8;'Lista de Precios'!$F$9;SI(F7='Lista de Precios'!$G$8;'Lista de Precios'!$G$9;0)))))\*G7<br />**- Misma lógica pero con 5 opciones. Devuelve $0/$90/$110/$130/$185 × personas<br />**Nota de arrastre: Todas estas fórmulas se arrastran de C a I (columna por turno), cambiando solo Ingreso!E7 → E8, E9... por cada turno. Las referencias a Lista de Precios van con $ para que no se muevan.**<br /><br />|
|-|

### 









**121. Calcular Descuentos**



**Contexto:** Se agregan 2 columnas nuevas en la hoja Ingreso (Clase 121): **Descuento** % (col Q) y **Descuento** $ (col R). El descuento se aplica según la cantidad de personas del turno.

**Tabla de descuentos (Lista de Precios fila 10-11):**

|**Personas**|**Descuento**|
|-|-|
|1 a 10|$0 (0%)|
|11 a 15|$10%|
|16 o +|$15%|



**Fórmula Descuento % (Q7):**

|=SI(G7<=10;'Lista de Precios'!$C$11;SI(G7<=15;'Lista de Precios'!$D$11;'Lista de Precios'!$E$11))|
|-|



Si personas ≤ 10 → 0% (celda C11)

Si personas ≤ 15 → 10% (celda D11)

Si no (16+) → 15% (celda E11)



**Fórmula Descuento $ (R7):**



|=(K7+L7+N7+O7)\*Q7/100|
|-|

* Suma todos los costos del turno: TOTAL cancha (K) + Extra Luz (L) + Vestuario (N) + Refrigerio (O)
* Multiplica por el % de descuento y divide en 100 para convertirlo a valor real



**Fórmula TOTAL INGRESOS Resumen (K9):**



|=SUMA(K4:K7)-K8|
|-|



Suma Horas Base + Extra Luz + Vestuario + Refrigerio → resta el total de descuentos

Ejemplo Turno 2 (12 personas → 10%):



TOTAL = $1.380 + Vestuario $720 + Refrigerio $1.560 = $3.660

Descuento = $3.660 × 10% = $366 ✅





|Exacto, es para convertir el porcentaje a decimal.<br />**Ejemplo:**<br />\- Total = $3.660<br />\- Descuento = 10<br /><br />Si haces **3.660 \* 10 = 36.600** → número gigante ❌<br />Entonces divides en 100: **36.600 / 100 = 366** → el 10% real ✅<br />Es lo mismo que hacer **3.660 \* 0,10** pero Excel guarda el descuento como **10** (no como **0,10**), entonces el **/100** lo convierte al porcentaje correcto.<br /><br /><br />y si el descuento es 50% le sacariamos el 50% real:<br /><br />**Sí exacto:**<br /><br />Total = $3.660<br />Descuento = 50<br />3.660 \* 50 / 100 = 1.830 → el 50% real ✅<br /><br />Es simplemente la fórmula matemática de siempre: valor \* porcentaje / 100|
|-|

### 



En Excel, la fecha base para calcular el número de días transcurridos es el 1 de enero de 1900

### R: La fecha base es el 0 de enero de 1900

### 

### 

### ¿Cómo interpreta Excel el tiempo transcurrido en horas, en relación a las fechas?

### R: Cada hora del dia se interpreta como una fracción de un dia





----

### Resumen de lo aprendido



|1.Funciones lógicas<br />2\. Listas desplegables<br />3\. Formatos condicionales<br />4\. Operar con valores de tiempo<br />5\. Estrategias para construir plantillas|
|-|

### 



### 

### 

### 

### 









