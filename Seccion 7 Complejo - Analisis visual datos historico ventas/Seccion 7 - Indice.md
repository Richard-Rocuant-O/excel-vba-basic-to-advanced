\[\[Indice]]





**80. Introducción al Formato Condicional en Excel**

* Presentación de lo que se vera



**81. Aplicar Formato Condicional en Excel**

* Opciones de formato condicional: **REGLAS PARA RESALTAR CELDAS**



**82. Otras Reglas Preconfiguradas**

* Reglas para valores superiores e inferiores
* Barra de datos
* Escalas de color
* Conjuntos de iconos



**83. Porcentajes y Percentiles**

**Percentiles:** Valor **estadístico** para comparar un **conjunto ordenado** de casos



En las mayorías de los casos se usara **PERCENTIL.INC (incluye los valores 0 y 100)
PERCENTIL.EXC (no incluye los valores de 0 y 100)**



* =25\*SUMA($C$3:$C$24)/100
* =PERCENTIL.INC($C$3:$C$24;0,25)
* =PERCENTIL.EXC(C3:C24;0,25)
* =RANGO.PERCENTIL.INC(C3:C24;F9)



**-------------------------------------------------**

**84. Tipos de Valores para Conjunto de Iconos**



**Pregunta 1: Explicame porque en los porcentaje el 29 tiene colores diferentes**

**R: NUMEROS** usa valores absolutas y en **PORCENTAJE** usa porcentajes relativos al rango:



En NÚMEROS:

🟢 Verde → valor >= 50

🟡 Amarillo → entre 25 y 50

🔴 Rojo → menor a 25



El 29 esta entre 25 y 50 -> 🟡 Amarillo

En **PORCENTAJE**:

🟢 Verde → en el top 50% de los valores

🟡 Amarillo → entre el 25% y 50%

🔴 Rojo → en el 25% más bajo



**(valor - mínimo) / (máximo - mínimo) × 100**

**Ejemplos rápidos con la misma lista (Min=10, Max=92):**



77 → (77-10)/(92-10) = 81% → 🟢 Verde

32 → (32-10)/(92-10) = 27% → 🟡 Amarillo

14 → (14-10)/(92-10) = 5% → 🔴 Rojo



---

**Porcentaje —** usa la posición del valor entre el mínimo y máximo:

| Qué tan lejos está el valor del mínimo, en relación al rango total. Fórmula: (valor - min) / (max - min) × 100



**Percentil —** usa la posición del valor dentro de la lista ordenada:

| En qué puesto queda el valor cuando ordenas todos los datos de menor a mayor. Fórmula: puesto / total de valores × 100



**La diferencia clave: Porcentaje** depende de los valores extremos (min/max), Percentil depende de cuántos valores hay por debajo.



**-------------------------------------------------**



**85. Administrar Reglas Creadas**

* Opción de administrar reglas

**86. Copiar y Pegar Formato Condicional en Excel**

* Rellenar arrastrando, y pulsar en "Rellenar formatos solo"
* CONTROL + ALT + V



**87. Formatos Condicionales Basados en Fórmulas**

* Documentado en archivo **87 Formatos+Condicionales+Basados+en+Fórmulas**





**--------------------------------------------------------**

**88. Fórmulas para Determinar en Qué Celdas Aplicar Formato**



**DIASEM devuelve el número del día de la semana de una fecha:**

Por ejemplo si C3 = 15-02-2022 (martes):

* **=DIAMSEN(C2;2)->** devuelve **2** (porque con tipo 2, lunes = 1, martes=2)







**=DIASEM(C3;2) — el 2 indica el tipo de semana:**

1 → semana empieza en Domingo

2 → semana empieza en Lunes (lunes=1, martes=2... domingo=7)

3 → semana empieza en Lunes pero lunes=0

El 2 es el más usado en países de habla hispana donde la semana empieza el lunes.





**\[\[\[=DIASEM(C3;2)>5 dice: ¿el día de la semana es mayor que 5?]]]**

Con tipo 2 (lunes=1):

* Lunes=1, Martes=2, Miércoles=3, Jueves=4, Viernes=5, **Sábado=6, Domingo=7**



Entonces >5 significa -> **es Sabado o Domingo**



**\[\[\[HALLAR(texto\_buscado; dentro\_del\_texto) — busca si un texto existe dentro de otro texto y devuelve la posición donde lo encontró.]]]**

**Ejemplo:**



**=HALLAR("Pedro"; "Pedro García") → devuelve 1 (lo encontró en la posición 1)**

**Si no lo encuentra → devuelve error #¡VALOR!**



**En formato condicional se usa porque si encuentra el texto devuelve un número (verdadero) y colorea la celda, si no encuentra devuelve error (falso) y no colorea.**



**--------------------------------------------------------**



**89. Múltiples Reglas Simultaneas**

* **Siempre va a tener prioridad el formato conficional por sobre el relleno directo (el marcado)**



**¿Si varias reglas de formato condicional se aplican a la misma celda, ¿cómo decide Excel qué regla tiene prioridad?:**

**R:** Excel aplica las reglas en el orden en que fueron creadas, pero puede modificarse este orden manualmente





**90. Borrar Reglas de Formato Condicional:**

* \[ya sabido]
