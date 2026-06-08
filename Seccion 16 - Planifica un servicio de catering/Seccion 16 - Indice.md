###### **207. Meta del Día 16: 01/04/2026**

**Crear diagrama de Gantt, uno de los usos mas comunes son:**

1. Distribuir tareas que tienen duración determianda entre los miembros de equipo
2. Visualizar duración de cada una de las etapas que tiene un determinado proceso a lo largo del tiempo



**Aprenderemos a conscruir el diagram de gannt de 2 maneras:**

1. Manualmente
2. Usando una función



















###### **208: Estructura del Diagrama de Gantt en Excel (forma manual): Archivo: 208 Estructura del Diagrama de Gantt en Excel (forma manual)**

1. Partir de los datos de una tabla
2. Elaborar grafico
3. Filas = recursos
4. Columnas = tiempo

\---

* Lo primero que hacemos es hacer a que toda la tabla de A-B-C hasta 51 nombrarla: "tabla"

Después copiamos todos los nombres de fila 4 hasta a:a!



=B3+$B$2	=C3+$B$2	=D3+$B$2	=E3+$B$2	=F3+$B$2	=G3+$B$2	=H3+$B$2	=I3+$B$2	=J3+$B$2	=K3+$B$2	=L3+$B$2	=M3+$B$2	=N3+$B$2	=O3+$B$2	=P3+$B$2	=Q3+$B$2	=R3+$B$2	=S3+$B$2	=T3+$B$2	=U3+$B$2	=V3+$B$2	=W3+$B$2	=X3+$B$2	=Y3+$B$2	=Z3+$B$2	=AA3+$B$2





















###### **209: Prueba lógica para Establecer Inicio (Forma Manual): 209 Prueba lógica para Establecer Inicio**

Seleccionar B2 y darle a **VISTA -> Imovilizar -> Inmovilizar paneles**



**1ra forma:**

En B2 anotar primero: **=BUSCARV(A2;tabla;2;FALSO)**

Lo cambiamos a absoluto relativo: **=BUSCARV($A2;tabla;2;FALSO)**
La fila estaría fija y solo la columna cambia



**2da forma:**

**=SI(BUSCARV($A2;tabla;2;FALSO)<B$1;1;0)**

**<B$1:** La fila estaría dinámica y columna estari fija

**$A2:** fila absoluta y fila dinámica



=SI(BUSCARV($A2;tabla;2;FALSO)<B$1;1;0)	=SI(BUSCARV($A2;tabla;2;FALSO)<C$1;1;0)	=SI(BUSCARV($A2;tabla;2;FALSO)<D$1;1;0)	=SI(BUSCARV($A2;tabla;2;FALSO)<E$1;1;0)	=SI(BUSCARV($A2;tabla;2;FALSO)<F$1;1;0)	=SI(BUSCARV($A2;tabla;2;FALSO)<G$1;1;0)	=SI(BUSCARV($A2;tabla;2;FALSO)<H$1;1;0)	=SI(BUSCARV($A2;tabla;2;FALSO)<I$1;1;0)	=SI(BUSCARV($A2;tabla;2;FALSO)<J$1;1;0)	=SI(BUSCARV($A2;tabla;2;FALSO)<K$1;1;0)	=SI(BUSCARV($A2;tabla;2;FALSO)<L$1;1;0)	=SI(BUSCARV($A2;tabla;2;FALSO)<M$1;1;0)	=SI(BUSCARV($A2;tabla;2;FALSO)<N$1;1;0)	=SI(BUSCARV($A2;tabla;2;FALSO)<O$1;1;0)	=SI(BUSCARV($A2;tabla;2;FALSO)<P$1;1;0)	=SI(BUSCARV($A2;tabla;2;FALSO)<Q$1;1;0)	=SI(BUSCARV($A2;tabla;2;FALSO)<R$1;1;0)	=SI(BUSCARV($A2;tabla;2;FALSO)<S$1;1;0)	=SI(BUSCARV($A2;tabla;2;FALSO)<T$1;1;0)	=SI(BUSCARV($A2;tabla;2;FALSO)<U$1;1;0)	=SI(BUSCARV($A2;tabla;2;FALSO)<V$1;1;0)	=SI(BUSCARV($A2;tabla;2;FALSO)<W$1;1;0)	=SI(BUSCARV($A2;tabla;2;FALSO)<X$1;1;0)	=SI(BUSCARV($A2;tabla;2;FALSO)<Y$1;1;0)	=SI(BUSCARV($A2;tabla;2;FALSO)<Z$1;1;0)	=SI(BUSCARV($A2;tabla;2;FALSO)<AA$1;1;0)	=SI(BUSCARV($A2;tabla;2;FALSO)<AB$1;1;0)

=SI(BUSCARV($A3;tabla;2;FALSO)<B$1;1;0)	=SI(BUSCARV($A3;tabla;2;FALSO)<C$1;1;0)	=SI(BUSCARV($A3;tabla;2;FALSO)<D$1;1;0)	=SI(BUSCARV($A3;tabla;2;FALSO)<E$1;1;0)	=SI(BUSCARV($A3;tabla;2;FALSO)<F$1;1;0)	=SI(BUSCARV($A3;tabla;2;FALSO)<G$1;1;0)	=SI(BUSCARV($A3;tabla;2;FALSO)<H$1;1;0)	=SI(BUSCARV($A3;tabla;2;FALSO)<I$1;1;0)	=SI(BUSCARV($A3;tabla;2;FALSO)<J$1;1;0)	=SI(BUSCARV($A3;tabla;2;FALSO)<K$1;1;0)	=SI(BUSCARV($A3;tabla;2;FALSO)<L$1;1;0)	=SI(BUSCARV($A3;tabla;2;FALSO)<M$1;1;0)	=SI(BUSCARV($A3;tabla;2;FALSO)<N$1;1;0)	=SI(BUSCARV($A3;tabla;2;FALSO)<O$1;1;0)	=SI(BUSCARV($A3;tabla;2;FALSO)<P$1;1;0)	=SI(BUSCARV($A3;tabla;2;FALSO)<Q$1;1;0)	=SI(BUSCARV($A3;tabla;2;FALSO)<R$1;1;0)	=SI(BUSCARV($A3;tabla;2;FALSO)<S$1;1;0)	=SI(BUSCARV($A3;tabla;2;FALSO)<T$1;1;0)	=SI(BUSCARV($A3;tabla;2;FALSO)<U$1;1;0)	=SI(BUSCARV($A3;tabla;2;FALSO)<V$1;1;0)	=SI(BUSCARV($A3;tabla;2;FALSO)<W$1;1;0)	=SI(BUSCARV($A3;tabla;2;FALSO)<X$1;1;0)	=SI(BUSCARV($A3;tabla;2;FALSO)<Y$1;1;0)	=SI(BUSCARV($A3;tabla;2;FALSO)<Z$1;1;0)	=SI(BUSCARV($A3;tabla;2;FALSO)<AA$1;1;0)	=SI(BUSCARV($A3;tabla;2;FALSO)<AB$1;1;0)

=SI(BUSCARV($A4;tabla;2;FALSO)<B$1;1;0)	=SI(BUSCARV($A4;tabla;2;FALSO)<C$1;1;0)	=SI(BUSCARV($A4;tabla;2;FALSO)<D$1;1;0)	=SI(BUSCARV($A4;tabla;2;FALSO)<E$1;1;0)	=SI(BUSCARV($A4;tabla;2;FALSO)<F$1;1;0)	=SI(BUSCARV($A4;tabla;2;FALSO)<G$1;1;0)	=SI(BUSCARV($A4;tabla;2;FALSO)<H$1;1;0)	=SI(BUSCARV($A4;tabla;2;FALSO)<I$1;1;0)	=SI(BUSCARV($A4;tabla;2;FALSO)<J$1;1;0)	=SI(BUSCARV($A4;tabla;2;FALSO)<K$1;1;0)	=SI(BUSCARV($A4;tabla;2;FALSO)<L$1;1;0)	=SI(BUSCARV($A4;tabla;2;FALSO)<M$1;1;0)	=SI(BUSCARV($A4;tabla;2;FALSO)<N$1;1;0)	=SI(BUSCARV($A4;tabla;2;FALSO)<O$1;1;0)	=SI(BUSCARV($A4;tabla;2;FALSO)<P$1;1;0)	=SI(BUSCARV($A4;tabla;2;FALSO)<Q$1;1;0)	=SI(BUSCARV($A4;tabla;2;FALSO)<R$1;1;0)	=SI(BUSCARV($A4;tabla;2;FALSO)<S$1;1;0)	=SI(BUSCARV($A4;tabla;2;FALSO)<T$1;1;0)	=SI(BUSCARV($A4;tabla;2;FALSO)<U$1;1;0)	=SI(BUSCARV($A4;tabla;2;FALSO)<V$1;1;0)	=SI(BUSCARV($A4;tabla;2;FALSO)<W$1;1;0)	=SI(BUSCARV($A4;tabla;2;FALSO)<X$1;1;0)	=SI(BUSCARV($A4;tabla;2;FALSO)<Y$1;1;0)	=SI(BUSCARV($A4;tabla;2;FALSO)<Z$1;1;0)	=SI(BUSCARV($A4;tabla;2;FALSO)<AA$1;1;0)	=SI(BUSCARV($A4;tabla;2;FALSO)<AB$1;1;0)

=SI(BUSCARV($A5;tabla;2;FALSO)<B$1;1;0)	=SI(BUSCARV($A5;tabla;2;FALSO)<C$1;1;0)	=SI(BUSCARV($A5;tabla;2;FALSO)<D$1;1;0)	=SI(BUSCARV($A5;tabla;2;FALSO)<E$1;1;0)	=SI(BUSCARV($A5;tabla;2;FALSO)<F$1;1;0)	=SI(BUSCARV($A5;tabla;2;FALSO)<G$1;1;0)	=SI(BUSCARV($A5;tabla;2;FALSO)<H$1;1;0)	=SI(BUSCARV($A5;tabla;2;FALSO)<I$1;1;0)	=SI(BUSCARV($A5;tabla;2;FALSO)<J$1;1;0)	=SI(BUSCARV($A5;tabla;2;FALSO)<K$1;1;0)	=SI(BUSCARV($A5;tabla;2;FALSO)<L$1;1;0)	=SI(BUSCARV($A5;tabla;2;FALSO)<M$1;1;0)	=SI(BUSCARV($A5;tabla;2;FALSO)<N$1;1;0)	=SI(BUSCARV($A5;tabla;2;FALSO)<O$1;1;0)	=SI(BUSCARV($A5;tabla;2;FALSO)<P$1;1;0)	=SI(BUSCARV($A5;tabla;2;FALSO)<Q$1;1;0)	=SI(BUSCARV($A5;tabla;2;FALSO)<R$1;1;0)	=SI(BUSCARV($A5;tabla;2;FALSO)<S$1;1;0)	=SI(BUSCARV($A5;tabla;2;FALSO)<T$1;1;0)	=SI(BUSCARV($A5;tabla;2;FALSO)<U$1;1;0)	=SI(BUSCARV($A5;tabla;2;FALSO)<V$1;1;0)	=SI(BUSCARV($A5;tabla;2;FALSO)<W$1;1;0)	=SI(BUSCARV($A5;tabla;2;FALSO)<X$1;1;0)	=SI(BUSCARV($A5;tabla;2;FALSO)<Y$1;1;0)	=SI(BUSCARV($A5;tabla;2;FALSO)<Z$1;1;0)	=SI(BUSCARV($A5;tabla;2;FALSO)<AA$1;1;0)	=SI(BUSCARV($A5;tabla;2;FALSO)<AB$1;1;0)

=SI(BUSCARV($A6;tabla;2;FALSO)<B$1;1;0)	=SI(BUSCARV($A6;tabla;2;FALSO)<C$1;1;0)	=SI(BUSCARV($A6;tabla;2;FALSO)<D$1;1;0)	=SI(BUSCARV($A6;tabla;2;FALSO)<E$1;1;0)	=SI(BUSCARV($A6;tabla;2;FALSO)<F$1;1;0)	=SI(BUSCARV($A6;tabla;2;FALSO)<G$1;1;0)	=SI(BUSCARV($A6;tabla;2;FALSO)<H$1;1;0)	=SI(BUSCARV($A6;tabla;2;FALSO)<I$1;1;0)	=SI(BUSCARV($A6;tabla;2;FALSO)<J$1;1;0)	=SI(BUSCARV($A6;tabla;2;FALSO)<K$1;1;0)	=SI(BUSCARV($A6;tabla;2;FALSO)<L$1;1;0)	=SI(BUSCARV($A6;tabla;2;FALSO)<M$1;1;0)	=SI(BUSCARV($A6;tabla;2;FALSO)<N$1;1;0)	=SI(BUSCARV($A6;tabla;2;FALSO)<O$1;1;0)	=SI(BUSCARV($A6;tabla;2;FALSO)<P$1;1;0)	=SI(BUSCARV($A6;tabla;2;FALSO)<Q$1;1;0)	=SI(BUSCARV($A6;tabla;2;FALSO)<R$1;1;0)	=SI(BUSCARV($A6;tabla;2;FALSO)<S$1;1;0)	=SI(BUSCARV($A6;tabla;2;FALSO)<T$1;1;0)	=SI(BUSCARV($A6;tabla;2;FALSO)<U$1;1;0)	=SI(BUSCARV($A6;tabla;2;FALSO)<V$1;1;0)	=SI(BUSCARV($A6;tabla;2;FALSO)<W$1;1;0)	=SI(BUSCARV($A6;tabla;2;FALSO)<X$1;1;0)	=SI(BUSCARV($A6;tabla;2;FALSO)<Y$1;1;0)	=SI(BUSCARV($A6;tabla;2;FALSO)<Z$1;1;0)	=SI(BUSCARV($A6;tabla;2;FALSO)<AA$1;1;0)	=SI(BUSCARV($A6;tabla;2;FALSO)<AB$1;1;0)

=SI(BUSCARV($A7;tabla;2;FALSO)<B$1;1;0)	=SI(BUSCARV($A7;tabla;2;FALSO)<C$1;1;0)	=SI(BUSCARV($A7;tabla;2;FALSO)<D$1;1;0)	=SI(BUSCARV($A7;tabla;2;FALSO)<E$1;1;0)	=SI(BUSCARV($A7;tabla;2;FALSO)<F$1;1;0)	=SI(BUSCARV($A7;tabla;2;FALSO)<G$

















###### **210: La Función Y en Excel (Forma Manual): 210-211-212-213 La Función Y en Excel.xlsx**



=SI(Y(B3="PERRO";B5="GATO");"SI";"NO")

































###### **211: Verificar dos condiciones en Una Sola Formula: 210-211-212-213 La Función Y en Excel (Forma Manual).xlsx**

=SI(BUSCARV($A2;tabla;2;FALSO)<=B$1;1;0)



**Ahora vamos a ampliar la formula con la función Y.**

**ALT + ENTER** es para hacer salto de linea



Modificar esa formula a eso para que también cuente la fecha de termino:

=SI(Y(

BUSCARV($A2;tabla;2;FALSO)<=D$1;

BUSCARV($A2;tabla;3;FALSO)>=D$1);

1;0)

















###### **212: Asignar Colores al Diagrama: 210-211-212-213 La Función Y en Excel (Forma Manual).xlsx**

**Esto lo aplicamos cuando es = 0**

inicio ➡️ Formato Condicional ➡️nueva regla ➡️Utilice una fomula que determine las celdas para aplicar formato :

=B2=0 ➡️dar click en formato➡️color blanco



**Esto lo aplicamos cuando es = 1**

=B2=1 ➡️dar click en formato➡️color azul y relleno azul





























###### **213: Establecer Diferentes Categorías de Resultados en el Diagrama de Gantt (Forma Manual). 210-211-212-213 La Función Y en Excel.xlsx**



**fórmula elige al azar un departamento de la lista D2:D4 cada vez que la hoja se recalcula.**

=INDICE($D$2:$D$4; ALEATORIO.ENTRE(1; 3))



**Paso 1 — ALEATORIO.ENTRE genera un número aleatorio**

ALEATORIO.ENTRE(1; 3)

Genera un número entero aleatorio entre 1 y 3. → Resultado posible: **1**, **2** o **3**



**Paso 2 — INDICE busca en el rango**

INDICE($D$2:$D$4; 2)



El rango $D$2:$D$4 contiene:



|**Posición**|**Valor**|
|-|-|
|1|Ventas|
|2|Mantenimiento|
|3|Desarrollo|



INDICE devuelve el valor en la posición que entregó ALEATORIO.ENTRE.



**Paso 3 — Resultado final**

Cada vez que Excel recalcula, devuelve **aleatoriamente** uno de estos tres valores:

|Ventas<br />Mantenimiento<br />Desarrollo|
|-|



**En palabras simples:** la fórmula elige al azar un departamento de la lista D2:D4 cada vez que la hoja se recalcula.



\------

**Creamos la columna del auxilar:**

=BUSCARV(D2;$F$2:$G$4;2;0)



Seleccionamos tabla de A hasta E (de columna): tabla2



Ahora tenemos que modificar la formula de:
=SI(Y(

BUSCARV($A2;tabla;2;FALSO)<=B$1;

BUSCARV($A2;tabla;3;FALSO)>=B$1);

**1**;0)



para que en vez de que devuela 1 devuelva el area del trabajador

=SI(Y(

BUSCARV($A2;tabla;2;FALSO)<=B$1;

BUSCARV($A2;tabla;3;FALSO)>=B$1);

**BUSCARV($A2;tabla2;5;FALSO);**

0\)





Ahora lo siguiente es crear una nueva regla para 2 y 3.

vamos a formato condicional:

B2 = 3 = ROJO
B3 = 2 = VERDE

























###### **214. Crear Diagrama de Gantt con la Funcion Incorporada de Excel**

En este estamos usando el mismo archivo de **210-211-212-213 La Función Y en Excel.xlsx**
pero sacamos las ares y lo dejamos como el paso 212:

Con esta formula de aca:
=SI(Y(

BUSCARV($A2;tabla;2;FALSO)<=D$1;

BUSCARV($A2;tabla;3;FALSO)>=D$1);

1;0)



En column D ponermos duracion con formula: =C2-B2





Insertar➡️Barra 2D➡️barras apiladas

Click derecho sobre el cuadro blanco➡️Seleccionar datos➡️





\-----

\## 214. Crear Diagrama de Gantt con la Función Incorporada de Excel



\---



\*\*Paso 1 — Agregar columna Duración\*\*



1\. Click en celda \*\*D1\*\* → escribir `Duración`

2\. Click en \*\*D2\*\* → escribir:

```

=C2-B2

```

3\. Copiar hacia abajo hasta el último empleado



\---



\*\*Paso 2 — Insertar gráfico de barras apiladas\*\*



1\. Seleccionar columna \*\*B\*\* (Fecha Inicio)

2\. Pestaña \*\*Insertar\*\* → \*\*Gráfico de barras\*\* → \*\*Barras apiladas 2D\*\*



\---



\*\*Paso 3 — Seleccionar datos\*\*



1\. Click derecho sobre el gráfico → \*\*Seleccionar datos\*\*

2\. En \*\*Entradas de leyenda (Series)\*\* click en \*\*Agregar\*\*

3\. Agregar serie \*\*Duración\*\* apuntando a `=Hoja1!$D$1:$D$51`

4\. En \*\*Etiquetas del eje horizontal\*\* click en \*\*Editar\*\*

5\. En Rango de rótulos escribir:

```

=Hoja1!$A$2:$A$51

```

6\. \*\*Aceptar\*\*



\---



\*\*Paso 4 — Formato condicional por departamento\*\*



Seleccionar rango `$B$2:$AB$51` y crear 4 reglas:



| Fórmula | Color |

|---|---|

| `=$B2=3` | Rojo |

| `=$B2=2` | Verde |

| `=$B2=1` | Azul |

| `=$B2=0` | Sin formato |



\---

\---

\---

\---





Paso — Ajustar el eje horizontal

Las fórmulas que calculan los límites son:

=K.ESIMO.MENOR(B2:B51;1)   →  fecha más temprana de Inicio

=K.ESIMO.MENOR(C3:C52;1)   →  fecha más temprana de Fin

Esos números son fechas en formato numérico interno de Excel.



Click sobre el eje horizontal (las fechas de abajo del gráfico) → panel derecho Opciones del eje → Límites:



Mínimos → escribir el resultado de K.ESIMO.MENOR(B2:B51;1) → 45298

Máximos → puedes dejarlo automático o poner el resultado de K.ESIMO.MENOR(C3:C52;1)





Así las barras de Duración arrancan exactamente desde la primera fecha real, sin espacio vacío al principio.









