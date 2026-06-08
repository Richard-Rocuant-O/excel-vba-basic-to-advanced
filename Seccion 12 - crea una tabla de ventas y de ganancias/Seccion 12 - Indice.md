###### **153. META DEL DIA:**

1. Saber usar tablas



###### **154. Qué Son y Por Qué Usamos Tablas de Excel: "154. Qué Son y Por Qué Usamos Tablas de Excel.xlsx"**

* TABLAS DE EXCEL no es lo mismo que TABLAS DINAMICAS
* Las tablas permiten referencias estructuradas e integridad de datos.
* Diferencia en grupos de datos relacionados y tablas de excel



###### **155. Convertir tus Datos en Tablas de Excel: "154. Qué Son y Por Qué Usamos Tablas de Excel.xlsx"**

* **1ra forma:** Inicio ➡️ dar formato como tabla
* **2da forma:** Ctrl + t



Para deshacer de tabla de excel a conjunto de tablas relacionadas es:

* **1ra forma:** Diseño de tabla ➡️ convertir en rango
* **2da forma:** Click derecho ➡️ tabla ➡️ convertir en rango



###### **156. Los Elementos de la Tabla de Excel: archivo usado: "154. Qué Son y Por Qué Usamos Tablas de Excel.xlsx"**

1. encabezados
2. filas con bandas las celdas de cada 2 colores
3. filas de totales: **importante: es seleccionar primero una celda en tu tabla de excel para que se active diseño de tabla**
Diseño de tabla ➡️ check en fila de totales
4. columnas de datos:
5. **columnas calculadas:** Aplican las formulas de forma inmediata a todas las otras celdas de esa columna de tabla





###### **157. Editar el Diseño de la Tabla de Excel:archivo usado: "154. Qué Son y Por Qué Usamos Tablas de Excel.xlsx"**

El apartado mas interesante es el de las fila con bandas, permiten la legibilidad de la informacn

1. Es editable, para editar es: **importante: es seleccionar primero una celda en tu tabla de excel para que se active diseño de tabla**
diseño de tabla ➡️ estilos de tabla ➡️ seleccionar el que mas te guste



**2.** Para hacer uno personalizable es "Nuevo estilo de tabla"
Establecer como estilo de tabla predeterminado para este documento (se aplica para todas las tablas)





###### **158. Opciones de la Tabla de Excel: archivo usado: "154. Qué Son y Por Qué Usamos Tablas de Excel.xlsx"**

1. **Segmentadores:** son como filtros rapidos que podemos aplicar sobre un determinado campo de la tabla que eligamos

**Diseño de tabla** ➡️ **Opciones de estilos de tabla**

1. Activar/Desactivar filas con bandas

2\. Activar/Desactivar primera columna

3\. Activar/Desactivar ultima columna

1\. Activar/Desactivar columnas con bandas



**Diseño de tabla** ➡️ **Herramientas** ➡️ **Insertar segmentación de datos**

**La segmentación es básicamente un filtro normal pero con interfaz visual — por debajo hacen lo mismo.**









###### **159. Referencias Estructuradas en Tablas de Excel**



**Documentación de Microsoft:** https://support.microsoft.com/es-es/office/usar-referencias-estructuradas-con-las-tablas-de-excel-f5ed2452-2337-4f71-bed3-c8ae6d2b276e

**¿Qué son?:** Son nombres automáticos que Excel crea al convertir un rango en tabla. En vez de usar coordenadas como C2:C7, usás el nombre de la tabla y el encabezado de columna.



**Sin tabla (referencia normal):**

|=SUMA(C2:C7)|
|-|



**Con tabla (referencia estructurada):**

|=SUMA(Empleados\[Salario])|
|-|



**¿Qué referencias se generan solas?**

|**Referencia**|**Qué representa**|
|-|-|
|Tabla1|Toda la tabla sin encabezados|
|Tabla1\[Salario]|Columna completa "Salario"|
|\[@Salario]|Solo el valor de esa columna en la fila actual|
|Tabla1\[#Encabezados]|Solo la fila de encabezados|
|Tabla1\[#Totales]|Solo la fila de totales|



**La gran ventaja: son dinámicas**

Si agregás filas a la tabla, la fórmula se actualiza sola. Con un rango normal tendrías que editar C2:C7 a mano cada vez.



**Ejemplo práctico con tabla "Empleados":**

|=SUMA(Empleados\[Salario])        → suma toda la columna Salario<br />=PROMEDIO(Empleados\[Salario])    → promedio de la columna<br />=\[@Salario]\*12                   → salario anual de la fila actual|
|-|



**Cómo nombrar bien tu tabla:**

* Ir a **Diseño de tabla → Nombre de tabla** (arriba a la izquierda)
* Usar nombres descriptivos: **Empleados, Ventas2025, Inventario**
* Sin espacios (usá guion bajo: **Ventas\_2025)**
* Sin caracteres especiales **(%, \&, $)**



**Funciones vistas:
1.** =SUMA(ventas\[Monto Vendido])

**2.** =SUMA(ventas\[#Totales])







###### **160. Integridad de Datos en Excel: 160. Integridad+de+Datos**

Se habla de integridad porque tiene que ver que los datos ingresados sean:

1. Correctos
2. Completos
3. y que esten completamente de acuerdo a los parámetros que nosotros establecemos



**Aplica tanto a celdas regulares de excel como a celdas particulares**



**Primera función ya dada:** =SI(ESBLANCO($B$3);"";$B$3+C6)

Click en **Datos➡️herramientas de datos➡️Validación de datos**

**Ventana validación de datos:**

**Criterio de validación:**

1. **Permitir:** Fecha
2. **Datos:** Mayor que
3. **Fecha inicial:** hoy()



**Mensaje de entrada:**

1. Atencion

2\. Solo ingrese fechas numericas a partir del dia de hoy



**Mensaje de error:**

1. Verifique el valor ingresado

2\. Solo puede ingresar fechas numericas a partir del dia de hoy



###### **161. Total de Datos: 161. Total de Datos**

**Recuento:** =SUBTOTALES(103;\[Comisión Vendedor])

**Min:** =SUBTOTALES(105;\[Costos Operativos])





###### **162. Cambiar el Tamaño de la Tabla de Excel: 162. Cambiar el Tamaño de la Tabla de Excel**

1. **Herramienta "Cambiar Tamaño"**

Diseño de la tabla ➡️cambiar tamaño de la tabla



**2. Insertar fila o columna:**

Click derecho ➡️columna de la tabla a la izquierda o filas de la tabla arriba
Click derecho ➡️Eliminar



o seleccionar el borde y **CTRL + +**



**3. Escribiendo al lado:**

Pararte al lado de la columna y escribir al lado



**4. Copiar y pegar:**

Copiar y pegar un conjunto de datos **(OJO al concepto)** y pegarlo al lado de la tabla de excel (eso automáticamente lo convierte en parte de el)



**4. Triangulo azul:**

Seleccionar un triangulo y empezar a moverlo.



###### **163 y 164. Proyecto del Día 12 y Solución:** 

###### 

