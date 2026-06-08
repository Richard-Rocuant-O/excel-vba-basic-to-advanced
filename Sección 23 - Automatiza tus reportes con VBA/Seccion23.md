### **322. Meta del Día 23:**

* Vamos a estar automatizando la creación de reportes

**REGLA DORADA 4 DE LA PROGRAMACION:** Codifica simplemente y en porciones (descomponer el código en general, en varios subprocesos)



se decargar los archivos de:

1. Norte.xlsx
2. Sur.xlsx
3. Este.xlsx
4. Oeste.xlsx
5. Mod\_Reporte\_2010.txt
6. Mod\_Reporte\_2013.txt



### ***323. Introducción a Reportes Automatizados en VBA (no hay contendido, solo presentación de lo que se construira)***

### 

### ***324. Aclaración para Usuarios de Office 2010 (no se presenta contenido, solo dice que usemos office 2010 o 2013 según version tengamos)***

# 











### **325. Grabando el Esqueleto del Código con VBA: archivo: este.xlsm**



1. Damos a "grabar macro"

1.1 Nombre de la macro: "AgregarNuevaHoja"

1.2 Pulsamos nueva hoja: +

1.3 Ctrol + P

1.4 Orientación horizontal + Ajustar hoja en una pagina

1.5 Detener macro



2\. Damos a "grabar macro"

**2.1 Nombre macro: "GananciaPorDia"**

2.2 Damos click a campo Fecha y campo Ganancia

2.3 ctrol + shift + flecha abajo \[para ir a campo ganancia mantenemos pulsado ctrol y...] ctrol + shift + flecha abajo

2.4 Generar grafico de "Columnas agrupadas"

2.5 cortar

2.6 cambiar a hoja1

2.7 pegar



**3. Nombre: "GananciaPorVentas" (mismos pasos)**

3.1 seleccionamos campo: Fecha

3.2 damos a CTROL + E para seleccionar toda tabla completa

3.3 insertar -> tablas dinámicas recomendadas ->

3.4 Damos click a la primera tabla dinámica que nos aparece que se llama: "Suma de Ganancia por Vendedor"

3.5 Detenemos la macro



**4. Nombre: "GananciaPorCategoria" (mismos pasos)**

4.1 seleccionamos campo: Fecha

4.2 damos a CTROL + E para seleccionar toda tabla completa

4.3 insertar -> tablas dinámicas recomendadas ->

4.4 Damos click a la primera tabla dinámica que nos aparece que se llama: "Suma de Ganancia por Categoria"

4.5 Detenemos la macro



**en hoja 1**

**5. Nombre: "AgregarComentario" (mismos pasos)**

5.1 A1: Reporte mensual para MES de AÑO en la Región REGION

5.2 A2: La ganancia total para MES de AÑO en la región REGION fue $XXX

5.3 A3: El vendedor con mejor desempeño fue CUALQUIERA , alcanzando una ganancia de $XXX

5.4 A4: La categoría que generó más ganancias fue CUALQUIERA , logrando una ganancia de $XXX





**Este es todo el hueso de la programación necesaria para elaborar los informes**



En las siguientes lecciones lo vamos a ir deconstruyendo parte por parte



































### **326. Ajustar el Código de *AgregarNuevaHoja* en VBA: Archivo: Mod\_Reporte\_2013.txt**



**Comenzamos creando backup:**

1. **Insertar modulo 2**
2. **Renombrar modulo 1: Mod\_CodigoOrignal**



Agregamos **Option Explicit** para forzar el tipado



1. Objetivos de **'AgregarHojaNueva'**

1.1 Agregar una hoja nueva

1.2 Orientalar horizontalmente

1.3 Ajustarla al tamaño de la pagina





**Resultado final de la depuración:**

|Option Explicit                     'Fuerza a declarar las variables<br />Dim MiHojaNueva As String  <br /><br />Private Sub AgregarNuevaHoja()<br />'Código completo<br />'Agrega una nueva hoja<br /><br />    'Agregar hoja nueva<br />    Sheets.Add After:=ActiveSheet<br />    <br />    'Orientar la página horizontalmente<br />    ActiveSheet.PageSetup.Orientation = xlLandscape<br />       <br />    'Dimensionar hoja nueva<br />    With ActiveSheet.PageSetup<br />        .FitToPagesWide = 1<br />        .FitToPagesTall = 1<br />    End With<br />    <br />    'Retiene el nombre de la hoja recién creada<br />    MiHojaNueva = ActiveSheet.Name<br />    <br />    <br />    <br />End Sub<br />|
|-|







**Explicación de cloude:**



|# Lección 326 — Depurar `AgregarNuevaHoja()`<br /><br />El grabador de macros genera código lleno de propiedades que no necesitamos.<br />La lección enseña a quedarse solo con lo esencial.<br /><br />\*\*Objetivos de la subrutina:\*\*<br />- Objetivo 1: agregar una hoja nueva<br />- Objetivo 2: orientarla horizontalmente<br />- Objetivo 3: ajustarla al tamaño de página<br /><br />---<br /><br />## Código antes vs. después<br /><br />### ANTES — \~40 líneas generadas por el grabador<br /><br />`vba<br />Sub AgregarNuevaHoja()<br />  Sheets.Add After:=ActiveSheet<br />  Application.PrintCommunication = False<br />  With ActiveSheet.PageSetup<br />    .PrintTitleRows = ""<br />    .PrintTitleColumns = ""<br />  End With<br />  Application.PrintCommunication = True<br />  ActiveSheet.PageSetup.PrintArea = ""<br />  Application.PrintCommunication = False<br />  With ActiveSheet.PageSetup<br />    .LeftHeader = ""<br />    .CenterHeader = ""<br />    .LeftMargin = Application.InchesToPoints(0.7)<br />    .RightMargin = Application.InchesToPoints(0.7)<br />    .Orientation = xlLandscape<br />    .Draft = False<br />    .PaperSize = xlPaperA4<br />    .FitToPagesWide = 1<br />    .FitToPagesTall = 1<br />    '... +25 líneas más ...<br />  End With<br />End Sub<br />`<br /><br />### DESPUÉS — 10 líneas limpias y comentadas<br /><br />`vba<br />Option Explicit             'Fuerza a declarar las variables<br />Dim MiHojaNueva As String   'Retiene el nombre de la hoja nueva<br /><br />Private Sub AgregarNuevaHoja()<br />'Código completo<br />'Agrega una nueva hoja<br /><br />    'Agregar hoja nueva<br />    Sheets.Add After:=ActiveSheet<br /><br />    'Orientar la página horizontalmente<br />    ActiveSheet.PageSetup.Orientation = xlLandscape<br /><br />    'Dimensionar hoja nueva<br />    With ActiveSheet.PageSetup<br />        .FitToPagesWide = 1<br />        .FitToPagesTall = 1<br />    End With<br /><br />    MiHojaNueva = ActiveSheet.Name<br /><br />End Sub<br />`<br /><br />---<br /><br />## Desglose línea por línea<br /><br />\| # \| Línea de código \| Qué hace \|<br />\|---\|---\|---\|<br />\| 1 \| `Option Explicit` \| Obliga a declarar todas las variables. Si usas una variable sin `Dim`, VBA lanza error. Previene bugs por typos. \|<br />\| 2 \| `Dim MiHojaNueva As String` \| Variable a nivel de módulo. Guarda el nombre de la hoja nueva para que las demás subrutinas puedan referenciarlo. \|<br />\| 3 \| `Sheets.Add After:=ActiveSheet` \| Crea una hoja nueva inmediatamente después de la hoja activa. Objetivo 1 ✓ \|<br />\| 4 \| `ActiveSheet.PageSetup.Orientation = xlLandscape` \| Cambia la orientación de la hoja recién creada a horizontal. `xlLandscape` es una constante de Excel. Objetivo 2 ✓ \|<br />\| 5 \| `.FitToPagesWide = 1` / `.FitToPagesTall = 1` \| Dentro del bloque `With`: ajusta el contenido al ancho y alto de 1 página de impresión. Objetivo 3 ✓ \|<br />\| 6 \| `MiHojaNueva = ActiveSheet.Name` \| Captura el nombre que Excel asignó automáticamente a la hoja nueva (ej. `"Hoja2"`) y lo guarda en la variable para usarlo en otras subrutinas. \|<br /><br />---<br /><br />## ¿Por qué se eliminaron las otras \~30 líneas?<br /><br />\| Líneas eliminadas \| Razón \|<br />\|---\|---\|<br />\| `Application.PrintCommunication = False/True` \| El grabador las inserta para optimizar velocidad en configuraciones masivas. Con tan pocas propiedades, son innecesarias. \|<br />\| `.LeftHeader`, `.CenterHeader`, `.LeftMargin`… \| Son los valores por defecto. No cambian nada. El grabador los escribe siempre, aunque no hayas tocado esa opción. \|<br />\| `.PrintTitleRows`, `.PrintTitleColumns` \| Sin datos relevantes para este reporte. Se eliminan sin afectar el resultado. \|<br />\| `.Draft`, `.PaperSize`, `.Zoom`… \| Propiedades que ya tenían el valor deseado por defecto. Redundantes. \|<br /><br />> \*\*Regla general:\*\* si el grabador escribe una propiedad con su valor por defecto, es seguro eliminarla. El código resultante hace exactamente lo mismo.<br /><br />---<br /><br />## Flujo de trabajo completo de la lección<br /><br />\| Paso \| Acción \|<br />\|---\|---\|<br />\| 1 \| Guardar el libro como `.xlsm` para no perder el código grabado \|<br />\| 2 \| Insertar Módulo 2, copiar código original allí como respaldo (`Mod\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\_CódigoOriginal`) \|<br />\| 3 \| Trabajar en Módulo 1, agregar `Option Explicit` al inicio \|<br />\| 4 \| Identificar y conservar solo las 3 líneas esenciales de `AgregarNuevaHoja` \|<br />\| 5 \| Declarar `MiHojaNueva As String` a nivel de módulo \|<br />\| 6 \| Marcar la Sub como `Private` y agregar comentarios descriptivos \||
|-|



































### **327. Ajustar el Código de GananciaPorDia en VBA (Parte I): Analizar GanaciaPorDia()**





Esta lección analiza la segunda subrutina del proyecto. El objetivo es entender

qué hace cada bloque de código antes de hacerlo dinámico en la parte II.



**----**

#### **Código actual (grabado, sin limpiar)**



|Sub GanaciaPorDia()<br /><br />    Range("A6").Select<br />    Range(Selection, Selection.End(xlDown)).Select<br />    Range("A6:A337,G6").Select<br />    Range("G6").Activate<br />    Range(Selection, Selection.End(xlDown)).Select<br /><br />    ActiveSheet.Shapes.AddChart2(201, xlColumnClustered).Select<br />    ActiveChart.SetSourceData Source:=Range("Este!$A$6:$A$337,Este!$G$6:$G$337")<br /><br />    ActiveChart.Parent.Cut<br />    Sheets("Hoja1").Select  'cambiar esto<br />    Range("A5").Select<br />    ActiveSheet.Paste<br /><br />    ActiveSheet.ChartObjects("Gráfico 1").Activate<br />    ActiveSheet.Shapes("Gráfico 1").ScaleWidth 1.3375, msoFalse, \_<br />        msoScaleFromTopLeft<br /><br />End Sub|
|-|



**----**

#### **Los 4 bloques del código**



##### **🔴 Bloque 1 — Selecciona información de origen**

|Range("A6").Select<br />Range(Selection, Selection.End(xlDown)).Select<br />Range("A6:A337,G6").Select<br />Range("G6").Activate<br />Range(Selection, Selection.End(xlDown)).Select|
|-|



Selecciona la columna A (fechas) desde A6 hasta el final,

luego agrega la columna G (ganancias) desde G6 hasta el final.

Estas son las dos series de datos que alimentarán el gráfico.



&#x09;**Estas 5 líneas son útiles y se conservan.**



**Desglose línea por línea**

|Línea|Qué hace|
|-|-|
|Range("A6").Select|Va a la celda A6 y la selecciona. Es el punto de partida de la columna de fechas.|
|Range(Selection, Selection.End(xlDown)).Select|Desde A6, extiende la selección hacia abajo hasta la última celda con datos. Equivale a Ctrl + Shift + ↓. Resultado: A6:A337.|
|Range("A6:A337,G6").Select|Amplía la selección para incluir también G6. Ahora hay dos zonas seleccionadas: columna A completa + celda G6.|
|Range("G6").Activate|Mueve el cursor activo a G6 sin perder la selección múltiple. Necesario para que el siguiente End(xlDown) parta desde G6.|
|Range(Selection, Selection.End(xlDown)).Select|Igual que la línea 2, pero desde G6: extiende hacia abajo hasta el final de la columna G. Resultado final: A6:A337 + G6:G337.|









##### **🔵 Bloque 2 — Crea el gráfico**

|ActiveSheet.Shapes.AddChart2(201, xlColumnClustered).Select<br />ActiveChart.SetSourceData Source:=Range("Este!$A$6:$A$337,Este!$G$6:$G$337")|
|-|



* **AddChart2(201, xlColumnClustered)** — crea un gráfico de columnas agrupadas.
* **SetSourceData** — le asigna el origen de datos (columnas A y G de la hoja "Este").





**Desglose línea por línea**

|**Línea**|**Qué hace**|
|-|-|
|**ActiveSheet.Shapes.AddChart2(201, xlColumnClustered).Select**|Crea un gráfico nuevo en la hoja activa. **201** es el estilo visual. **xlColumnClustered** define el tipo: columnas agrupadas. Lo deja seleccionado al crearlo.|
|**ActiveChart.SetSourceData Source:=Range("Este!$A$6:$A$337,Este!$G$6:$G$337")**|Le dice al gráfico de dónde tomar los datos. **Este!** es el nombre de la hoja. **$A$6:$A$337** son las fechas (eje X). **$G$6:$G$337** son las ganancias (eje Y). El **$** fija referencias absolutas.|



**Problema:** el rango está hardcodeado **(A6:A337,** hoja **"Este").**

Hay que hacerlo dinámico en la Parte II.







##### **🟢 Bloque 3 — Ubica el gráfico en la hoja nueva**

|ActiveChart.Parent.Cut<br />Sheets("Hoja1").Select  'cambiar esto<br />Range("A5").Select<br />ActiveSheet.Paste|
|-|





* Corta el gráfico de la hoja de datos.
* Lo pega en **"Hoja1"** a partir de la celda A5.





**Desglose línea por línea**

|Línea|Qué hace|
|-|-|
|**ActiveChart.Parent.Cut**|**ActiveChart** es el gráfico. <br />**.Parent** es el objeto shape que lo contiene. <br />**.Cut** lo corta (como **Ctrl + X**). <br />El gráfico queda en el portapapeles.|
|**Sheets("Hoja1").Select**|Navega a la hoja llamada **"Hoja1".** Hardcodeado — se reemplazará por Sheets(MiHojaNueva).Select.|
|**Range("A5").Select**|Selecciona la celda A5 como punto de destino donde se pegará el gráfico.|
|**ActiveSheet.Paste**|Pega el gráfico cortado en la hoja actual, a partir de A5.|





**Problema: Sheets("Hoja1")** está hardcodeado.

Debe reemplazarse por la variable **MiHojaNueva** creada en la subrutina anterior.









##### **🟡 Bloque 4 — Ajusta el gráfico a la página**

|ActiveSheet.ChartObjects("Gráfico 1").Activate<br />ActiveSheet.Shapes("Gráfico 1").ScaleWidth 1.3375, msoFalse, \_<br />    msoScaleFromTopLeft|
|-|



Redimensiona el gráfico para que encaje en la página.





**Desglose línea por línea**



|Línea|Qué hace|
|-|-|
|ActiveSheet.ChartObjects("Gráfico 1").Activate|Activa el objeto gráfico llamado "Gráfico 1". Necesario para poder manipularlo en la siguiente línea.|
|ActiveSheet.Shapes("Gráfico 1").ScaleWidth 1.3375, msoFalse, msoScaleFromTopLeft|Redimensiona el ancho. **1.3375** = factor de escala (33.75% más ancho). <br />**msoFalse** = escala respecto al tamaño actual, no al original. <br />**msoScaleFromTopLeft** = el punto de anclaje es la esquina superior izquierda.|



**Problema:** el nombre "Gráfico 1" también puede variar.

Hay que hacerlo dinámico.



**---------------------**

#### **Qué hay que hacer en la Parte II**

El código funciona, pero está **hardcodeado** en tres puntos críticos:



|**Problema**|**Línea afectada**|**Solución**|
|-|-|-|
|Nombre de hoja fijo|Sheets("Hoja1").Select|Usar variable MiHojaNueva|
|Rango fijo hasta fila 337|"Este!$A$6:$A$337"|Variable que detecte la última fila|
|Nombre de hoja origen fijo|"Este!..."|Variable que capture la hoja activa|
|Nombre del gráfico fijo|"Gráfico 1"|Variable que capture el nombre real|





El objetivo de la Parte II es que la macro funcione con **cualquier libro,** sin importar el nombre de la hoja ni cuantas filas tenga la data.



































### 

### **328. Ajustar el Código de GananciaPorDia en VBA (Parte II) - *GananciaPordia()* Parte II: Hacerla Dinámica**



El objetivo es reemplazar todos los valores hardcodeados por variables, para que la macro función con cualquier libro, hoja o cantidad de filas.



#### **Problema que resuelve esta lección**



En la Parte I, el código tenia tres valores fijos que lo hacían frágil

|**Valor hardcodead**|**Problema**|
|-|-|
|"Este!$A$6:$A$337"|Solo funciona con la hoja llamada "Este" hasta la fila 337|
|"Este!$G$6:$G$337"|Igual — fijo en hoja y fila|
|Sheets("Hoja1").Select|Solo funciona si la hoja destino se llama "Hoja1"|



#### **Las 4 variables nuevas**



|**Dim** MiHojaOrigen As **String**       'Nombre de la hoja activa (origen de datos)<br />**Dim** MiFecha **As** **String**            'Rango dinámico de la columna A (fechas)<br />**Dim** MiGanancia **As** **String**         'Rango dinámico de la columna G (ganancias)<br />**Dim** GananciaPorDiaInfo **As** **String** 'String completo para SetSourceData|
|-|



#### 

#### **Que guarda cada una**



|**Variable**|**Valor que captura**|**Ejemplo**|
|-|-|-|
|**MiHojaOrigen**|Nombre de la hoja activa|**"Este"**|
|**MiFecha**|Dirección del rango A6 hasta el último dato|**"$A$6:$A$337"**|
|**MiGanancia**|Dirección del rango G6 hasta el último dato|**"$G$6:$G$337"**|
|**GananciaPorDiaInfo**|String ensamblado para el gráfico|**"'Este'!$A$6:$A$337,'Este'!$G$6:$G$337"**|





#### **Cómo se asignan los valores**



|MiHojaOrigen = ActiveSheet.Name<br />MiFecha      = Range(Range("A6"), Range("A6").End(xlDown)).Address<br />MiGanancia   = Range(Range("G6"), Range("G6").End(xlDown)).Address|
|-|



**Desglose línea por línea**

|**Linea**|**Que hace**|
|-|-|
|**MiHojaOrigen = ActiveSheet.Name**|Captura el nombre de la hoja activa al momento de ejecutar la macro. Si la hoja se llama "Este", guarda **"Este".**|
|**Range(Range("A6"), Range("A6").End(xlDown)).Address**|Calcula el rango desde A6 hasta la última celda con datos en la columna A. .**Address** retorna la dirección como string (**"$A$6:$A$337").**|
|**Range(Range("G6"), Range("G6").End(xlDown)).Address**|Igual pero para la columna G. Retorna **"$G$6:$G$337".**|



**Clave: .Address** no selecciona nada, solo devuelve la dirección del rango como texto. Por eso se puede asignar directamente a una variable String







#### **Construcción del string dinámico GananciaPorDiaInfo**



Esta es la linea mas compleja. Ensambla el string que antes era fijo:



|GananciaPorDiaInfo = "'" \& MiHojaOrigen \& "'!" \& MiFecha \& ",'" \& MiHojaOrigen \& "'!" \& MiGanancia|
|-|









\-----------------------------------------------------------------------------------------------------------------------------



Es una sola línea, no varias. La vamos a descomponer pieza por pieza de izquierda a derecha.

El objetivo es construir este string final:

|**'Este'!$A$6:$A$337,'Este'!$G$6:$G$337**|
|-|



Cada **\&** es una concatenación (pegar texto.



**Pieza 1:** "'" Comillas que contienen un apostrofe. Aporta: '

**Pieza 2: \& MiHojaOrigen** El nombre de la hoja activa. Aporta: **Este**

**Pieza 3: \&"'!"** Apostrofe + signo de exclamación. Aporta: **'!**

&#x09;Hasta aquí tenemos: **'Este'!**



**Pieza 4: \& Mi fecha** El rango de la columna A calculado dinámicamente. Aporta: **$A$6:$A$337**

&#x09;Hasta aquí tenemos: **'Este'!$A$6:$A$337**



**Pieza 5: \& ",'"** Coma + apostrofe. La coma separa las dos series del grafico. Aporta: **,'**

**Pieza 6: \& MiHojaOrigen** El nombre de la hoja otra vez, porque la segunda serie también viene de la misma hoja. Aporta: **Este**

**Pieza 7: \& "'!"** Apostrofe + exclamación de nuevo. Aporta: **'!**

&#x09;Hasta aquí tenemos: **'Este'!$A$6:$A$337,'Este'!**

**Pieza 8: \& MiGanancia** El rango de la columna G. Aporta: **$G$6:$G$337**

&#x09;**Resultado final:** 'Este'!$A$6:$A$337,'Este'!$G$6:$G$337



Eso es exactamente lo que antes estaba hardcodeado aquí:

|Source:=Range("Este!$A$6:$A$337,Este!$G$6:$G$337")|
|-|



**Ahora en cambio se pone la variable:**

|Source:=Range(GananciaPorDiaInfo)|
|-|



Y funciona con cualquier hoja y cualquier cantidad de filas.





\-----------------------------------------------------------------------------------------------------------------------------

**Por qué los apóstrofes**

En Excel, cuando una hoja tiene nombre compuesto (ej. **"Sucursal Este"**), la referencia

requiere apóstrofes: **'Sucursal Este'!$A$6:$A$337**. Si el nombre es simple (una sola palabra)

los apóstrofes son opcionales pero **no generan error**, así que se incluyen siempre

para mayor compatibilidad.



**Visualización del ensamblado**

|"'"  \&  MiHojaOrigen  \&  "'!"  \&  MiFecha  \&  ",'"  \&  MiHojaOrigen  \&  "'!"  \&  MiGanancia<br /> '        Este             '!    $A$6:$A$337    ,'        Este             '!    $G$6:$G$337|
|-|





**Resultado final del string:**

|'Este'!$A$6:$A$337,'Este'!$G$6:$G$337|
|-|







#### **Código final con variables aplicadas**

|Sub GanaciaPorDia()<br /><br />    **Dim** MiHojaOrigen       **As String<br />**    **Dim** MiFecha            **As String<br />**    **Dim** MiGanancia         **As String<br />**    **Dim** GananciaPorDiaInfo **As String<br /><br />**    'Capturar información dinámica<br />    MiHojaOrigen = ActiveSheet.Name<br />    MiFecha      = Range(Range("A6"), Range("A6").End(xlDown)).Address<br />    MiGanancia   = Range(Range("G6"), Range("G6").End(xlDown)).Address<br /><br />    'Construir el string de origen para el gráfico<br />    GananciaPorDiaInfo = "'" \& MiHojaOrigen \& "'!" \& MiFecha \& \_<br />                         ",'" \& MiHojaOrigen \& "'!" \& MiGanancia<br /><br />    'Crear el gráfico con origen dinámico<br />    ActiveSheet.Shapes.AddChart2(201, xlColumnClustered).Select<br />    ActiveChart.SetSourceData Source:=Range(GananciaPorDiaInfo)<br /><br />    'Mover el gráfico a la hoja nueva<br />    ActiveChart.Parent.Cut<br />    Sheets("Hoja4").Select  'cambiar esto → usar MiHojaNueva<br />    Range("A5").Select<br />    ActiveSheet.Paste<br /><br />    'Ajustar tamaño del gráfico<br />    ActiveSheet.ChartObjects("Gráfico 1").Activate<br />    ActiveSheet.Shapes("Gráfico 1").ScaleWidth 1.3375, msoFalse, \_<br />        msoScaleFromTopLeft<br /><br />End Sub|
|-|







#### **Cambios respecto a la Parte I**

|**Parte I (hardcodeado)**|**Parte II (dinámico)**|
|-|-|
|**Source:=Range("Este!$A$6:$A$337,Este!$G$6:$G$337")**|**Source:=Range(GananciaPorDiaInfo)**|
|Fijo en hoja "Este" y fila 337|Se adapta a cualquier hoja y cualquier cantidad de filas|





#### **Qué queda pendiente**

**Sheets("Hoja4").Select** y **"Gráfico 1"** siguen hardcodeados.

Esto se resuelve en las próximas lecciones usando **MiHojaNueva** y variables para el nombre del gráfico.



































































### **329. Crear una Sub Inicial y una Llamada CapturarLaInformacion - Crear *ReporteMensualPorRegion()* y <i>CapturarLaInformacion()</i>**



El objetivo es reorganizar el módulo: extraer la lógica de captura de datos a su

propia subrutina, y crear una subrutina principal que orqueste todas las demás.



#### **El problema antes de esta lección**

Todo el código estaba mezclado dentro de **GananciaPorDia():**

* Las variables y su captura de valores
* La creación del grafico
* El movimiento del grafico



Esto lo hacia difícil de reutilizar. Si otra subrutina necesitaba los mismos datos, tenia que duplicar el código.





#### **Solución: separar responsabilidades**

Se crean dos subrutinas nuevas:



|**Subrutina**|**Rol**|
|-|-|
|**ReporteMensualPorRegion()**|**Menu principal:** Solo llama a las demás subrutinas en orden. Es la unica que se ejecuta manualmente|
|**CapturarLaInformacion()**|Captura todos los datos de origen y lso carga en las variables de modulo|





#### **Estructura final del modulo**

|Option Explicit                     'Fuerza a declarar las variables<br /><br />'--- VARIABLES DE MÓDULO (accesibles por todas las subrutinas) ---<br />Dim MiHojaNueva        As String    'Retiene el nombre de la hoja nueva<br />Dim MiHojaOrigen       As String    'Retiene el nombre de la hoja con los datos<br />Dim MiFecha            As String    'Retiene el rango donde se alojan las fechas<br />Dim MiGanancia         As String    'Retiene el rango donde se alojan las ganancias<br />Dim GananciaPorDiaInfo As String    'Construye el String con el rango de la información de origen<br /><br /><br />'--- SUBRUTINA PRINCIPAL ---<br />**Private Sub ReporteMensualPorRegion()<br /><br />**    CapturarLaInformacion<br />    AgregarNuevaHojaf<br />    GanaciaPorDia<br /><br />End Sub<br /><br /><br />'--- CAPTURA DE INFORMACIÓN ---<br />**Private Sub CapturarLaInformacion()<br /><br />**    'Obtiene el nombre de la hoja con la información de origen<br />    MiHojaOrigen = ActiveSheet.Name<br /><br />    'Captura el rango "Fecha" desde la columna A<br />    MiFecha = Range(Range("A6"), Range("A6").End(xlDown)).Address<br /><br />    'Captura el rango "Ganancia" desde la columna G<br />    MiGanancia = Range(Range("G6"), Range("G6").End(xlDown)).Address<br /><br />    'Construye la cadena de texto con la información para GanaciaPorDia<br />    GananciaPorDiaInfo = "'" \& MiHojaOrigen \& "'!" \& MiFecha \& \_<br />                         ",'" \& MiHojaOrigen \& "'!" \& MiGanancia<br /><br />End Sub<br /><br /><br />'--- AGREGA HOJA NUEVA ---<br />**Private Sub AgregarNuevaHoja()<br />**'Código completo<br />'Agrega una nueva hoja<br /><br />    'Agregar hoja nueva<br />    Sheets.Add After:=ActiveSheet<br /><br />    'Orientar la página horizontalmente<br />    ActiveSheet.PageSetup.Orientation = xlLandscape<br /><br />    'Dimensionar hoja nueva<br />    With ActiveSheet.PageSetup<br />        .FitToPagesWide = 1<br />        .FitToPagesTall = 1<br />    End With<br /><br />    'Retiene el nombre de la hoja recién creada<br />    MiHojaNueva = ActiveSheet.Name<br /><br />End Sub<br /><br /><br />'--- GRÁFICO GANANCIA POR DÍA ---<br />**Private Sub GanaciaPorDia()<br /><br />**    'Crea el gráfico<br />    ActiveSheet.Shapes.AddChart2(201, xlColumnClustered).Select<br />    ActiveChart.SetSourceData Source:=Range(GananciaPorDiaInfo)<br /><br />    'Corta/Copia/Pega el gráfico en donde lo querramos<br />    ActiveChart.Parent.Cut<br />    Sheets(MiHojaNueva).Select<br />    Range("A5").Select<br />    ActiveSheet.Paste<br /><br />    'Dimensiona el gráfico<br />    ActiveSheet.ChartObjects("Gráfico 1").Activate<br />    ActiveSheet.Shapes("Gráfico 1").ScaleWidth 1.3375, msoFalse, \_<br />        msoScaleFromTopLeft<br /><br />End Sub|
|-|



#### **Por qué las variables van a nivel de módulo**

Las variables **Dim** que estaban dentro de **GanaciaPorDia()** eran locales:

morían al terminar esa subrutina y ninguna otra podía usarlas.



Al moverlas al área de **Declaraciones** (fuera de toda Sub), pasan a ser

**variables de módulo:** viven durante toda la ejecución y cualquier subrutina

del módulo puede leerlas y escribirlas.



|Antes (local):                  Después (módulo):<br />┌─────────────────────┐         ┌─────────────────────────────┐<br />│ Sub GanaciaPorDia() │         │ Dim MiHojaOrigen As String  │ ← fuera de toda Sub<br />│   Dim MiHojaOrigen  │         │ Dim MiFecha As String       │<br />│   ...               │         │ Dim MiGanancia As String    │<br />│ End Sub             │         │                             │<br />└─────────────────────┘         │ Private Sub CapturarLa...   │<br />  solo visible aquí             │ Private Sub AgregarNueva... │<br />                                │ Private Sub GanaciaPorDia.. │<br />                                └─────────────────────────────┘<br />                                  visibles en todas las Subs|
|-|





#### **Como funciona ReporteMensualPorRegion()**

Es el **orquestador:** solo contiene llamadas a las otras subrutinas en orden.

Al ejecutarla, VBA entra en cada sub, la ejecuta completa, y vuelve para

llamar a la siguiente.



|ReporteMensualPorRegion()<br />    │<br />    ├─► CapturarLaInformacion()   → carga MiHojaOrigen, MiFecha, MiGanancia, GananciaPorDiaInfo<br />    │<br />    ├─► AgregarNuevaHoja()        → crea hoja nueva, guarda su nombre en MiHojaNueva<br />    │<br />    └─► GanaciaPorDia()           → crea el gráfico usando GananciaPorDiaInfo y MiHojaNueva|
|-|





&#x09;Esta es la única subrutina que se ejecuta manualmente.

&#x09;Las demás son **Private** y solo se llaman desde aquí.







#### **Cambio clave en GananciaPorDia()**

|Antes (hardcodeado)|Después (dinámico)|
|-|-|
|**Sheets("Hoja4").Select**|**Sheets(MiHojaNueva).Select**|





**MiHojaNueva** fue cargada por **AgregarNuevaHoja()** justo antes, así que

siempre apunta a la hoja recién creada sin importar cómo se llame.







#### **Que queda pendiente**

**"Grafico 1"** En el bloque de dimensionado sigue hardcodeado. Si el grafico se llama **"Grafico 2"** (porque ya hay uno previo), la macro falla. Esto se resuelve en la próxima lección con una variable que capture el nombre real del grafico.



































### **330. Aclaración para Evitar Errores en VBA: Aclaración para Evitar Errores al Ejecutar la Macro**



#### **Las 2 condiciones obligatorias antes de ejecutar**



**✅ Condición 1 — El cursor debe estar dentro de ReporteMensualPorRegion()**

Al ejecutar con F5 o F8, VBA ejecuta la subrutina donde esté el cursor.



|**Cursor ubicado en...**|**Qué ejecuta**|**Resultado**|
|-|-|-|
|**ReporteMensualPorRegion()**|Todo el flujo completo|✅ Correcto|
|**CapturarLaInformacion()**|Solo esa sub|❌ Incompleto|
|**AgregarNuevaHoja()**|Solo esa sub|❌ Incompleto|
|**GanaciaPorDia()**|Solo esa sub|❌ Error (variables vacías)|



El cursor puede estar en cualquier línea entre **Sub ReporteMensualPorRegion()**

y su **End Sub**. No importa en qué línea exacta, solo que esté dentro de esa sub.





**✅ Condición 2 — La hoja activa debe ser la hoja con los datos ("Este")**

**CapturarLaInformacion()** tiene esta línea:

|MiHojaOrigen = ActiveSheet.Name|
|-|



Captura el nombre de **la hoja que esté activa en ese momento.**

Si al ejecutar tienes seleccionada otra hoja, **MiHojaOrigen** guardará el nombre

incorrecto y todo el código que depende de ella fallará o dará resultados vacíos.



|**Hoja activa al ejecutar**|**MiHojaOrigen** recibe|Resultado|
|-|-|-|
|Hoja "Este" (datos)|"Este"|✅ Correcto|
|Hoja nueva / Hoja1 / cualquier otra|Nombre incorrecto|❌ Error o datos vacíos|







#### **Resumen visual del flujo correcto**



|1. Seleccionar la hoja "Este" (hoja con los datos)<br />            │<br />            ▼<br />2. Ir al editor VBA<br />            │<br />            ▼<br />3. Posicionar el cursor dentro de ReporteMensualPorRegion()<br />            │<br />            ▼<br />4. Ejecutar con F5 o F8<br />            │<br />            ▼<br />   CapturarLaInformacion  →  AgregarNuevaHoja  →  GanaciaPorDia  →  ...|
|-|





#### **Nota sobre limitaciones actuales**



Este código requiere esas dos condiciones manuales porque todavía no incluye

lógica para seleccionar automáticamente la hoja correcta antes de comenzar.

Un código más avanzado podría incluir algo como:



|Sheets("Este").Activate  'seleccionar la hoja correcta automáticamente|
|-|



al inicio de **ReporteMensualPorRegion(),** eliminando así la segunda condición manual.

Por ahora se mantiene simple y se deja como responsabilidad del usuario.































































### **331. Corregir el Nombre del Gráfico en VBA**

El problema: el nombre **"Gráfico 1"** estaba hardcodeado. Si al ejecutar la macro

ya existe un gráfico previo, Excel crea el nuevo como "Gráfico 2" y el código falla.



**---------**

#### **Por qué no se puede usar una variable para capturar el nombre**

Lo lógico sería hacer algo como:



|Dim MiGrafico As String<br />MiGrafico = ActiveChart.Name  'esto NO funciona como se espera|
|-|



El problema es que **ActiveChart.Name** no devuelve el nombre del objeto shape

(el que Excel usa en **ChartObjects** y **Shapes**), sino el nombre interno del chart.

Son dos cosas distintas. La solución es **asignarle un nombre fijo y conocido**

inmediatamente después de crearlo.



#### **La solución: asignar nombre fijo justo después de crear el gráfico**



La propiedad correcta es **ActiveChart.Parent.Name.**

|ActiveChart.Parent.Name = "GananciaPorDiaGrafico"|
|-|



* **ActiveChart ->** El grafico activo recién creado
* **.Parent ->** El objeto shape/contenedro que lo aloja en la hoja
* **.Name->** el nombre de ese conteneder (el que usan **ChartObjects** y **Shapes)**



Al asignarlo inmediatamente después de crearlo, siempre tendremos el mismo nombre sin importar cuantos gráficos previos existan en el libro.





#### **Codigo actualizado de *GananciaPorDia()***

|**Private Sub** GanaciaPorDia()<br /><br />    'Crea el gráfico<br />    ActiveSheet.Shapes.AddChart2(201, xlColumnClustered).Select<br />    ActiveChart.SetSourceData Source:=Range(GananciaPorDiaInfo)<br /><br />    'Asigna un nombre fijo al gráfico recién creado<br />    ActiveChart.Parent.Name = "GananciaPorDiaGrafico"<br /><br />    'Corta/Copia/Pega el gráfico en donde lo querramos<br />    ActiveChart.Parent.Cut<br />    Sheets(MiHojaNueva).Select<br />    Range("A5").Select<br />    ActiveSheet.Paste<br /><br />    'Dimensiona el gráfico<br />    ActiveSheet.ChartObjects("GananciaPorDiaGrafico").Activate<br />    ActiveSheet.Shapes("GananciaPorDiaGrafico").ScaleWidth 1.3375, msoFalse, \_<br />        msoScaleFromTopLeft<br /><br />End Sub|
|-|





#### **Cambios respecto a la lección anterior**

|**Antes**|**Después**|
|-|-|
|Sin asignación de nombre|**ActiveChart.Parent.Name = "GananciaPorDiaGrafico"**|
|**ChartObjects("Gráfico 1")**|**ChartObjects("GananciaPorDiaGrafico")**|
|**Shapes("Gráfico 1")**|**Shapes("GananciaPorDiaGrafico")**|





#### **Dónde se inserta la línea de nombre**

El orden dentro de la sub es importante:

|1. Crear el gráfico          → AddChart2(...)<br />2. Asignar origen de datos   → SetSourceData<br />3. ★ Asignar nombre fijo     → ActiveChart.Parent.Name = "GananciaPorDiaGrafico"<br />4. Cortar y pegar en hoja    → Parent.Cut → Sheets(MiHojaNueva) → Paste<br />5. Dimensionar               → ChartObjects("GananciaPorDiaGrafico").Activate → ScaleWidth|
|-|



Debe ir **después de crear** el gráfico y **antes de cortarlo**,

porque una vez cortado ya no está activo en la hoja de origen.



#### **Dónde se inserta la línea de nombre**







|Diferencia entre **ActiveChart.Name vs ActiveChart.Parent.Name<br />ActiveChart.Name** → es el nombre **interno** del chart como objeto de gráfico.<br />Devuelve algo como **"Módulo1 GanaciaPorDia"** o una referencia interna. No es el nombre que ves en el cuadro de nombres de Excel.<br /><br />**ActiveChart.Parent.Name →** es el nombre del **contenedor** (el shape/objeto) que envuelve al gráfico en la hoja. Es el nombre que ves arriba a la izquierda cuando seleccionas el gráfico en Excel, y es el mismo que usan **ChartObjects("...")** y **Shapes("...").<br /><br />-----<br />Analogia:** Imagina que el grafico es un cuadro colgado en la pared .<br /><br />- **ActiveChart →** el cuadro mismo (la pintura)<br />- **ActiveChart.Parent →** el marco que lo sostiene en la pared<br />- **ActiveChart.Name →** el título interno de la pintura<br />- **ActiveChart.Parent.Name →** la etiqueta pegada al marco, que es la que usa Excel para encontrarlo<br /><br />Cuando escribes **ChartObjects("Gráfico 1"),** Excel busca por la etiqueta del marco, no por el título interno. Por eso hay que usar **.Parent.Name.**|
|-|









































### **332. Corregir el Tamaño del Gráfico en VBA:**



En lugar de usar un **factor de escala hardcodeado** (**ScaleWidt 1.3375),** se reemplaza por **dimensiones basadas en rangos reales de la hoja**, para que el grafico tenga exactamente el tamaño que queremos.



#### **Objetivo visual del gráfico**



|**Dimensión**|**Referencia**|
|-|-|
|**Ancho**|Igual al ancho de las columnas A hasta K (límite de impresión de la hoja)|
|**Alto**|Igual al alto de las filas A6 hasta A21|
|**Posición**|Comienza desde fila 5 — deja filas 1-4 libres para comentarios|





#### **Cambio en el código**

**Antes (ScaleWidth hardcodeado)**

|'Dimensiona el gráfico<br />ActiveSheet.ChartObjects("GananciaPorDiaGrafico").Activate<br />ActiveSheet.Shapes("GananciaPorDiaGrafico").ScaleWidth 1.3375, msoFalse, \_<br />    msoScaleFromTopLeft|
|-|



**Problemas:**

* **ChartObjects(...).Activate** es innecesario — el gráfico ya está activo.
* **ScaleWidth 1.3375** es un factor relativo hardcodeado que depende del tamaño inicial del gráfico y varía entre ejecuciones.





#### **Después (dimensiones basadas en rangos)**



|'Dimensiona el gráfico<br />ActiveSheet.Shapes("GananciaPorDiaGrafico").Width  = Range("a:k").Width<br />ActiveSheet.Shapes("GananciaPorDiaGrafico").Height = Range("a6:a21").Height|
|-|





#### **Desglose línea por línea**

|**Línea**|**Qué hace**|
|-|-|
|**...Width = Range("a:k").Width**|Toma el ancho total de las columnas A a K y lo asigna como ancho del gráfico. Coincide exactamente con el límite de impresión de la hoja.|
|**...Height = Range("a6:a21").Height**|Toma el alto total de las filas 6 a 21 y lo asigna como alto del gráfico. 16 filas de altura.|



**.Width y .Height sobre un Range devuelven el tamaño en puntos de ese rango.**

**Al asignarlo al shape, el gráfico adopta exactamente ese tamaño.**





#### **Codigo final de *GananciaPorDia()***

|Private Sub GanaciaPorDia()<br /><br />    'Crea el gráfico<br />    ActiveSheet.Shapes.AddChart2(201, xlColumnClustered).Select<br />    ActiveChart.SetSourceData Source:=Range(GananciaPorDiaInfo)<br /><br />    'Asigna un nombre fijo al gráfico recién creado<br />    ActiveChart.Parent.Name = "GananciaPorDiaGrafico"<br /><br />    'Corta/Copia/Pega el gráfico en donde lo querramos<br />    ActiveChart.Parent.Cut<br />    Sheets(MiHojaNueva).Select<br />    Range("A5").Select<br />    ActiveSheet.Paste<br /><br />    'Dimensiona el gráfico<br />    ActiveSheet.Shapes("GananciaPorDiaGrafico").Width  = Range("a:k").Width<br />    ActiveSheet.Shapes("GananciaPorDiaGrafico").Height = Range("a6:a21").Height<br /><br />End Sub|
|-|













































### **333. Corregir el Título del Gráfico en VBA**



El gráfico mostraba por defecto el encabezado de la columna (**"Ganancia"**).

Esta lección cambia ese título a **"Ganancia por Día".**





#### **Por qué se graba una macro aparte para esto**



Cuando se crea un gráfico y se le edita el título manualmente, el grabador genera

**cientos de líneas** de código con todas las propiedades del título (fuente, tamaño,

color, alineación, etc.). Buscar la línea útil dentro de ese bloque es tedioso.



La estrategia es:

1. Grabar una macro nueva que solo cambie el título

2\. El código generado es mucho más corto y la línea útil es fácil de encontrar

3\. Copiar solo esa línea al módulo principal y descartar el resto



#### **La línea útil del código grabado**

|ActiveChart.ChartTitle.Text = "Ganancia por Día"|
|-|



Todo lo demás que genera el grabador (formato de fuente, alineación, párrafo, etc.)

son valores por defecto que se pueden eliminar.



#### **Dónde se agrega en GanaciaPorDia()**

Se agrega al final, después de dimensionar el gráfico:

|'Dimensiona el gráfico<br />ActiveSheet.Shapes("GananciaPorDiaGrafico").Width  = Range("a:k").Width<br />ActiveSheet.Shapes("GananciaPorDiaGrafico").Height = Range("a6:a21").Height<br /><br />'Cambia el título del gráfico<br />ActiveChart.ChartTitle.Text = "Ganancia por Día"|
|-|



&#x09;**ActiveChart** sigue siendo el gráfico activo en este punto porque fue el último

&#x09;en ser manipulado. No se necesita activarlo de nuevo.







#### **Código final completo de GanaciaPorDia()**

|Private Sub GanaciaPorDia()<br />'Genera y ajusta el gráfico de Ganancias por Día<br /><br />    'Crea el gráfico<br />    ActiveSheet.Shapes.AddChart2(201, xlColumnClustered).Select<br />    ActiveChart.SetSourceData Source:=Range(GananciaPorDiaInfo)<br /><br />    'Cambia el nombre del gráfico<br />    ActiveChart.Parent.Name = "GananciaPorDiaGrafico"<br /><br />    'Corta/Copia/Pega el gráfico en donde lo querramos<br />    ActiveChart.Parent.Cut<br />    Sheets(MiHojaNueva).Select<br />    Range("A5").Select<br />    ActiveSheet.Paste<br /><br />    'Dimensiona el gráfico<br />    ActiveSheet.Shapes("GananciaPorDiaGrafico").Width  = Range("a:k").Width<br />    ActiveSheet.Shapes("GananciaPorDiaGrafico").Height = Range("a6:a21").Height<br /><br />    'Cambia el título del gráfico<br />    ActiveChart.ChartTitle.Text = "Ganancia por Día"<br /><br />End Sub|
|-|





#### **Resumen de la técnica**

|**Problema**|**Solución**|
|-|-|
|Encontrar una línea específica dentro de cientos generadas al editar un gráfico|Grabar una macro aparte que solo haga esa acción, extraer la línea útil y descartar el resto|





**------------------------------------------------YA HEMOS TERMINADO CON GANANCIAS POR DIA------------------------------------------------**



































































### **334. Crear las Tablas en VBA (SE refactoriza GananciasPorVentas())**



Se crean dos subrutinas nuevas: **GananciaPorVentas()** y **GananciaPorCategoria(),** que generan tablas dinámicas directamente en la hoja del informe.



#### **Código grabado original (antes de limpiar)**

Ambas subrutinas tenían estructura casi idéntica. Las diferencias eran:

* El campo de la tabla (**"Vendedor"** vs **"Categoria")**
* La hoja de destino (**"Hoja2"** vs **"Hoja3")**



|Sub GananciaPorVentas()<br />    Range("A6:G337").Select         **'eliminar<br />**    Sheets.Add                      **'eliminar<br />**    ActiveWorkbook.PivotCaches.Create(SourceType:=xlDatabase, SourceData:= \_<br />        "Este!R6C1:R337C7", Version:=6).CreatePivotTable TableDestination:= \_<br />        "Hoja2!R3C1", TableName:="TablaDinámica4", DefaultVersion:=6<br />    Sheets("Hoja2").Select          'eliminar<br />    Cells(3, 1).Select              'eliminar<br />    ActiveWorkbook.ShowPivotTableFieldList = True  'eliminar<br />    With ActiveSheet.PivotTables("TablaDinámica4").PivotFields("Vendedor")<br />        .Orientation = xlRowField<br />        .Position = 1<br />    End With<br />    ActiveSheet.PivotTables("TablaDinámica4").AddDataField ActiveSheet.PivotTables( \_<br />        "TablaDinámica4").PivotFields("Ganancia"), "Suma de Ganancia", xlSum<br />End Sub|
|-|











**--------------------------------Explicación parte por parte--------------------------------**

1. **Range("A6:G337").Select:** Selecciona el rango de datos. Se elimina porque esa info ya

**2. Sheets.Add:** Agrega una hoja nueva. Se elimina porque **AgregarNuevaHoja()** ya lo hizo antes.

**3. ActiveWorkbook.PivotCaches.Create(...)** Esta es la linea principal. Crea el "cache" - una copia interna de lso datos que Excel usa para construir la tabla dinámica. Piénsalo como preparar los ingredientes antes de cocinar.



Dentro tiene tres parámetros:

&#x20;  **3.1 SourceType:=xlDatabase ->** Le dice que el origen es un rango de celdas (una "base de 	datos"

&#x20;  **3.2 SourceData:="Este!R6C1:R337C7"->** Le indica exactamente de donde tomar los datos.     	Esta en formato RC (fila/columna):

&#x09;R6C1 = fila 6, columna 1 = A6

&#x09;R337C7= fila 337, columna 7 = G337

&#x20;  **3.3 Version:=6** -> version del motor de tabla dinámica. Se deja tal cual.



**4. .CreatePivotTable TableDestination:="Hoja2!R3C1", TableName:="TablaDinámica4"**

Encadenado al **Create** anterior. Toma el cache recién creado y genera la tabla dinámica en Hoja2, celda R3C1 (=C3). El nombre **"TablaDinamica4"** es el que el grabador le asigno automáticamente.



En el código limpio esto cambia a **ActiveSheet.Range("A22")** para ubicarla en la hoja del informe.



**5. Sheets("Hoja 2").Select** Navega a Hoja2. Se elimina porque ya estamos en la hoja correcta.



**6. Cells(3,1).select** Selecciona la celda C3 (fila 3, columna 1). Innecesario, se elimina.

**7. ActiveWorkbook.ShowPivotTableFieldList = True** Muestra el pnal de campos de la tabla dinámica en la pantalla. Solo afecta la UI, no la funcionalidad. Se elimina



**8. With ActiveSheet.PivotTables("TablaDinámica4").PivotFields("Vendedor")**

Configura el campo **"Vendedor"** dentro de la tabla.

* **.Operation = xlRowField ->** Lo pone como campo de filas (aparece en la columna izquierda)
* **.Position = 1 ->** lo coloca en la primera posición



**9. ActiveSheet.PivotTables("TablaDinámica4").AddDataField ...** Agrega el campo de valores a la tabla. Le dice:

* **PivotFields("Ganancia")->** usa la columna Ganancia
* **"Suma de Ganancia" ->** Ese sera el encabezado que aparece en la tabla
* **xlSum ->** La operación es suma





**--------------------------------FIN explicación de los por ques--------------------------------**



#### **Líneas eliminadas y por que**

|**Línea eliminada**|**Razón**|
|-|-|
|**Range("A6:G337").Select**|La información de origen ya está en **MiInfoTabla** (capturada en **CapturarLaInformacion**)|
|**Sheets.Add**|La hoja nueva ya fue creada por **AgregarNuevaHoja()**|
|**Sheets("Hoja2").Select**|Ya no se trabaja en una hoja separada; se usa **ActiveSheet**|
|**Cells(3, 1).Select**|Innecesario|
|**ActiveWorkbook.ShowPivotTableFieldList = True**|Solo muestra el panel de campos en la UI, no afecta la funcionalidad|











**---------------------MiInfoTabla vs GananciaPorDiaInfo---------------------**

**MiInfoTabla:**

es una variable que guarda un string con la dirección de los datos de origen para las tablas dinámicas.



Se construye así:

|MiInfoTabla = MiHojaOrigen \& "!" \& Range("A6").CurrentRegion.Address|
|-|



Resultado concreto: **"Este!$A$6:$G$337"**



**------**

La diferencia con **GananciaPorDiaInfo** es el formato que cada cosa necesita:

**Grafico** necesita dos rangos separados por coma (fechas + ganancias):

|'Este'!$A$6:$A$337,'Este'!$G$6:$G$337|
|-|



**Tabla dinámica** necesita un solo rango rectangular que cubra toda la tabla completa:

|Este!$A$6:$G$337|
|-|



Por eso son dos variables distintas. **GananciaPorDiaInfo** construe dos columnas sueltas para el grafico. **MiInfoTabla** construye un bloque completo para la tabla.



El **CurrentRegion** es la clave: desde A6 detecta automáticamente hasta donde llegan los datos en todas las direcciones, sin que tengas que hardcodear **G337**



**---------------------FIN explicación de MiInfoTabla vs GananciaPorDiaInfo---------------------**









#### **Nueva variable: MiInfoTabla**

Se agrega a **CapturarLaInformacion()** para proveer el origen de datos a ambas tablas.



|'Construir un string para origen de tablas<br />MiInfoTabla = MiHojaOrigen \& "!" \& Range("A6").CurrentRegion.Address|
|-|





**Que hace .CurrentRegion**

**Range("A6").Curren Región** selecciona automáticamente toda la región de datos

contigua a A6 (equivale a **Ctrl + Shift + \*).** .**Address** devuelve su dirección

como string **("$A$6:$G$337").**



Resultado de **MiInfoTabla: "Este!$A$6:$G$337"**

&#x09;A diferencia de **GananciaPorDiaInfo,** aquí **no se usan apostrofes** porque el origen de 	una tabla dinámica no requiere ese formato





**Declaración de la variable (nivel módulo)**

|Dim MiInfoTabla As String   'Construye el String para datos origen de ambas tablas|
|-|





#### **Codigo limpio de GananciaPorVentas()**



|**Private Sub** GananciaPorVentas()<br /><br />    'Crea la tabla dinámica con origen dinámico en la hoja activa<br />    ActiveWorkbook.PivotCaches.Create(SourceType:=xlDatabase, SourceData:= \_<br />        MiInfoTabla, Version:=6).CreatePivotTable TableDestination:= \_<br />        ActiveSheet.Range("A22"), TableName:="TablaDinámica4", DefaultVersion:=6<br /><br />    'Renombra la tabla para poder referirla de forma estable<br />    ActiveSheet.PivotTable("TablaDinámica4").Name = "GananciaPorVentas"<br /><br />    'Configura el campo de filas<br />    With ActiveSheet.PivotTables("GananciaPorVentas").PivotFields("Vendedor")<br />        .Orientation = xlRowField<br />        .Position = 1<br />    End With<br /><br />    'Agrega el campo de datos (Ganancia)<br />    ActiveSheet.PivotTables("GananciaPorVentas").AddDataField ActiveSheet.PivotTables( \_<br />        "GananciaPorVentas").PivotFields("Ganancia"), "Suma de Ganancia", xlSum<br /><br />**End Sub**|
|-|





#### **Desglose de la linea principal**

|ActiveWorkbook.PivotCaches.Create(SourceType:=xlDatabase, SourceData:=MiInfoTabla, Version:=6) \_<br />    .CreatePivotTable TableDestination:=ActiveSheet.Range("A22"), TableName:="TablaDinámica4"|
|-|

|**Parte**|**Qué hace**|
|-|-|
|**PivotCaches.Create(...)**|Crea el caché (memoria interna) con los datos de origen|
|**SourceType:=xlDatabase**|Indica que el origen es un rango de base de datos|
|**SourceData:=MiInfoTabla**|El rango dinamico construido en **CapturarLaInformacion**|
|**.CreatePivotTable**|Genera la tabla a partir del cache|
|**TableDestination:=ActiveSheet.Range("A22")**|La ubica en la celda A22 de la hoja activa|
|**TableName:="TablaDinámica4"**|Nombre temporal para poder renombrarla en la siguiente línea|





#### **Registro en ReporteMensualPorRegion()**

|**Private Sub** ReporteMensualPorRegion()<br />'Ejecuta el resto de las subs<br /><br />    'Invocar las otras subs<br />    CapturarLaInformacion<br />    AgregarNuevaHoja<br />    GanaciaPorDia<br />    GananciaPorVentas<br /><br />End Sub|
|-|





#### **Resultado**

La tabla queda en la hoja del informe desde la fila 22, debajo del grafico:

|**Etiquetas de fila**|**Suma de Ganancia**|
|-|-|
|Annette Dawson|1308,57|
|Ash Jenkins|1476,27|
|Elanor Rigsby|1354,58|
|Joe Short|938,64|
|Paul Johnson|1086,27|
|**Total general**|**6164,33**|



Las etiquetas **"Etiquetas de fila"** y **"Suma de ganancia"** se corrigen en la lección siguiente.





































### **335. Ajustar las Tablas en VBA**



1. **Pulsar en "Grabar Macro"**

**1.1 Nombre: "Etiqueta"**

**1.2** Cambiar etiqueta de fila a "vendedor"



2\. **Pulsar en "Grabar Macro"**

**2.1 Nombre:** "Moneda"

2.2 Posicionarse en B23 + \[Ctrol +Shift + flecha abajo]

2.3 Pulsar en botón de **Inicio**

**2.4** Pulsar en Moneda $



3\. **Pulsar en "Grabar Macro"**

**3.1 Nombre:** "Orden"

3.2 Seleccionar B3 + Click derecho + Ordenar -> Ordenar de mayor a menor





**-----------------------------------------------------------------------------------------**

Se agregan tres ajustes a **GananciaPorVentas()** grabando macros auxiliares y extrayendo solo las líneas útiles de cada una.



#### **Los 3 ajustes a realizar**

|#|**Ajuste**|**Que cambia**|
|-|-|-|
|1|Etiqueta|**"Etiquetas de fila"** -> **"Vendedor"**|
|2|Mondeda|Numeros sin formato -> formato moneda **$**|
|3|Orden|Alfabetico -> de mayor a menos ganancia|



#### **Como se obtuvo el código: grabar 3 macros auxiliares**



**Macro 1 - Etiqueta**

1. Pulsar **Grabar Macro ->** nombre: **"Etiqueta"**
2. Hacer clic en la celda que dice **"Etiquetas de fila"**
3. Escribir **"Vendedor"** y Enter
4. Detener grabación



**Macro 2 - Moneda**

1. Pulsar **Grabar Macro ->** nombre: **"Moneda"**
2. Posicionarse en **B23** (primer valor numerico)
3. Presionar **Ctrol + Shift + ↓** para seleccionar hasta el ultimo dato dinámicamente
4. Ir a **Inicio ->** botón **Modena $**
5. Deterner grabación



**Macro 3 - Orden**

1. Pulsar **Grabar Macro** -> nombre: **"Orden"**
2. Seleccionar **B23**
3. Click derecho -> **Ordenar -> Ordenar de mayor a menor**
4. Detener grabación



#### **Código grabado en Modulo2(Antes de limpiar)**

|**Sub etiqueta()<br />**    Range("A22").Select<br />    ActiveSheet.PivotTables("GananciaPorVentas").CompactLayoutRowHeader = "Vendedor"<br />    Range("A23").Select<br />**End Sub<br /><br />Sub Moneda()<br />**    Range("B23").Select<br />    Range(Selection, Selection.End(xlDown)).Select<br />    Selection.Style = "Currency"<br />**End Sub<br /><br />Sub Orden()<br />**    Range("B23").Select<br />    ActiveSheet.PivotTables("GananciaPorVentas").PivotFields("Vendedor").AutoSort \_<br />        xlDescending, "Suma de Ganancia", ActiveSheet.PivotTables("GananciaPorVentas"). \_<br />        PivotColumnAxis.PivotLines(1), 1<br />**End Sub**|
|-|





#### **Líneas útiles extraídas de cada macro**

**De etiqueta() -> 1 linea**

|ActiveSheet.PivotTables("GananciaPorVentas").CompactLayoutRowHeader = "Vendedor"|
|-|

Cambia el encabezado de la columna de filas de **"Etiquetas de fila"** a **"Vendedor"**



**De Moneda()-> 1 linea (simplificada)**

|Range(Range("B23"), Range("B23").End(xlDown)).Style = "Currency"|
|-|



Selecciona desde B23 hasta el ultimo dato dinámicamente y aplica formato moneda.

Se simplifico fusionando las tres líneas originales en una sola.



**De Orden() -> 1 linea (recortada)**

|ActiveSheet.PivotTables("GananciaPorVentas").PivotFields("Vendedor").AutoSort \_<br />    xlDescending, "Suma de Ganancia"|
|-|



Ordena el campo **"Vendedor"** de mayor a menor según **"Suma de Ganancia".** Se elimino el resto de parámetros que el grabador agrego y que no son necesarios.





#### **Código final completo de GananciaPorVentas()**



|**Private Sub** GananciaPorVentas()<br /><br />    'Agregar la tabla<br />    ActiveWorkbook.PivotCaches.Create(SourceType:=xlDatabase, SourceData:= \_<br />        MiInfoTabla, Version:=6).CreatePivotTable TableDestination:= \_<br />        ActiveSheet.Range("A22"), TableName:="TablaDinámica4", DefaultVersion:=6<br /><br />    'Cambiar el nombre de la tabla<br />    ActiveSheet.PivotTables("TablaDinámica4").Name = "GananciaPorVentas"<br /><br />    'Agregar el campo "Vendedor"<br />    **With** ActiveSheet.PivotTables("GananciaPorVentas").PivotFields("Vendedor")<br />        .Orientation = xlRowField<br />        .Position = 1<br />    **End With<br /><br />**    'Agregar los valores<br />    ActiveSheet.PivotTables("GananciaPorVentas").AddDataField ActiveSheet.PivotTables( \_<br />        "GananciaPorVentas").PivotFields("Ganancia"), "Suma de Ganancia", xlSum<br /><br />    'Cambiar la etiqueta<br />    ActiveSheet.PivotTables("GananciaPorVentas").CompactLayoutRowHeader = "Vendedor"<br /><br />    'Cambiar moneda<br />    Range(Range("B23"), Range("B23").End(xlDown)).Style = "Currency"<br /><br />    'Ordena de mayor a menor<br />    ActiveSheet.PivotTables("GananciaPorVentas").PivotFields("Vendedor").AutoSort \_<br />        xlDescending, "Suma de Ganancia"<br /><br />**End Sub**|
|-|





#### **Resultado final de la tabla**

|Vendedor|Suma de Ganancia|
|-|-|
|Ash Jenkins|$ 1.476,27|
|Elanor Rigsby|$ 1.354,58|
|Annette Dawson|$ 1.308,57|
|Paul Johnson|$1.086,27|
|Joe Short|$938,64|
|**Total General**|**$6.164,33**|

































































### **336. Trasladar las Tablas en VBA**

Se crea **GananciaPorCategoria()** copiando el código de **GananciaPorVentas()** y adaptando los valores que cambian entre ambas tablas.



#### **Estrategia: copiar y adaptar**

En lugar de construir **GananciaPorCategoria()** desde cero, se copia todo el código de **GananciaPorVentas()** y se modifican solo los puntos donde difieren.





#### **Diferencias entre ambas tablas**



|**Aspecto**|**GananciaPorVentas**|**GananciaPorCategoria**|
|-|-|-|
|Posición en la hoja|**ActiveSheet.Range("A22")**|**ActiveSheet.Range("D22")**|
|Nombre de la tabla|**"GanciaPorVentas"**|**"GananciaPorCategoria"**|
|Campo de orden|**PivotFields("Vendedor")**|**PivotFields("Categoria")**|
|Rango de moneda|**Range("B23")**|**Range("E23")**|
|Etiqueta|"**Vendedor"**|**"Vendedor"** (igual, se deja igual)|



&#x09;La tabla de categorías se ubica en D22 para aparecer al lado de la tabla de 	vendedores.





#### **Codigo final de GananciaPorCategoria()**



|**Private Sub** GananciaPorCategria()<br /><br />    'Agregar la tabla<br />    ActiveWorkbook.PivotCaches.Create(SourceType:=xlDatabase, SourceData:= \_<br />        MiInfoTabla, Version:=6).CreatePivotTable TableDestination:= \_<br />        ActiveSheet.Range("D22"), TableName:="TablaDinámica4", DefaultVersion:=6<br /><br />    'Cambiar el nombre de la tabla<br />    ActiveSheet.PivotTables("TablaDinámica4").Name = "GananciaPorCategria"<br /><br />    'Agregar el campo "Categoría"<br />    **With** ActiveSheet.PivotTables("GananciaPorCategria").PivotFields("Categoría")<br />        .Orientation = xlRowField<br />        .Position = 1<br />    **End With<br /><br />**    'Agregar los valores<br />    ActiveSheet.PivotTables("GananciaPorCategria").AddDataField ActiveSheet.PivotTables( \_<br />        "GananciaPorCategria").PivotFields("Ganancia"), "Suma de Ganancia", xlSum<br /><br />    'Cambiar la etiqueta<br />    ActiveSheet.PivotTables("GananciaPorCategria").CompactLayoutRowHeader = "Vendedor"<br /><br />    'Cambiar moneda<br />    Range(Range("E23"), Range("E23").End(xlDown)).Style = "Currency"<br /><br />    'Ordena de mayor a menor<br />    ActiveSheet.PivotTables("GananciaPorCategria").PivotFields("Categoría").AutoSort \_<br />        xlDescending, "Suma de Ganancia"<br /><br />**End Sub**|
|-|





#### **ReporteMensualPorRegion() actualizado**



|Private Sub ReporteMensualPorRegion()<br />'Ejecuta el resto de las subs<br /><br />    'Invocar las otras subs<br />    CapturarLaInformacion<br />    AgregarNuevaHoja<br />    GanaciaPorDia<br />    GananciaPorVentas<br />    GananciaPorCategria<br /><br />End Sub|
|-|





#### **Resultado final en la hoja**

Las dos tablas quedan una al lado de la otra desde la fila 22:



**\*\*Tabla A (desde A22) — por Vendedor\*\***



**Vendedor | Suma de Ganancia**

Ash Jenkins | $ 1.476,27

Elanor Rigsby | $ 1.354,58

Annette Dawson | $ 1.308,57

Paul Johnson | $ 1.086,27

Joe Short | $ 938,64

Total general | $ 6.164,33



**\*\*Tabla B (desde D22) — por Categoría\*\***



**Categoría | Suma de Ganancia**

Vestimenta | $ 3.642,65

Hogar | $ 2.041,78

Comestibles | $ 479,90

Total general | $ 6.164,33





























































### **337. Comentarios - Construir un String Dinámicamente en VBA (solo en A1)**

El objetivo es hacer que los 4 comentario del reporte (A1,A2,A3,A4) se construyan dinamicanente con valores reales en lugar de texto fijo en mayúsculas. Esta lección trabaja **solo con A1.**





#### **Problema inicial - código grabado para A1**

|Range("A1").\*\*Select<br />\*\*ActiveCell.FormulaR1C1 = "Reporte Mensual para MES de AÑO en la Región REGION"|
|-|



**MES, AÑO** y **REGION** son texto fijo - no dinámico.





#### **Optimización - eliminar Select + FormulaR1C1**

Se reemplaza por:

|Range("A1").Value = "Reporte Mensual para MES de AÑO en la Región REGION"|
|-|



Si ya sabemos el rango y queremos poner un valor, usamos **.Value** directamente. No necesitamos **Select + ActiveCell.FormulaR1C1.**





#### **Variables para los valores dinámicos**

|**Dim** MiMes    **As String**    'Retiene el mes del reporte<br />**Dim** MiAnio   **As String**    'Retiene el año del reporte<br />**Dim** MiRegion **As String**    'Retiene la región del reporte|
|-|



&#x09;Se evita la **Ñ** en nombres de variables por compatibilidad con versiones de Excel no 	configuradas en español.

Estas variables se declaran **dentro de AgregarComentario()** porque son locales a esta subrutina.





#### **Captura de datos desde la hoja origen**

|MiHojaOrigen = ActiveSheet.Name   'Eliminar luego — uso temporal<br /><br />MiMes    = MonthName(Month(Sheets(MiHojaOrigen).Range("B3").Value))<br />MiAnio   = Year(Sheets(MiHojaOrigen).Range("B3").Value)<br />MiRegion = Sheets(MiHojaOrigen).Range("C7").Value|
|-|



**Desglose línea por línea**

|**Linea**|**Que hace**|
|-|-|
|**MiHojaOrigen = ActiveSheet.Name**|Captura el nombre de la hoja activa temporalmente. Se eliminara al integrar con **CapturaLaInformacion()**|
|**Sheets(MiHojaOrigen).Range("B3").Value**|Entra a la hoja de origen y toma el valor de B3. Resultado: **01/01/2016**|
|**Month(...)**|Extrae el numero de mes de esa fecha.<br />Resultado: **1**|
|**MonthName(Month(...))**|Convierte el nuero de mes en nombre. Resultado: **"enero"**|
|**Year(...)**|Extrae el año de la fecha. Resultado: **2016**|
|**Sheets(MiHojaOrigen).Range("C7").Value**|Toma el valor de C7 directamente - ya es texto. Resultado: **"Este"**|



**Month()** devuelve el numero.

**MonthName()** devuelve el nombre en texto. Se necesitan ambas anidadas para obtener **"enero"** en lugar de **1.**





#### **Construcción del string dinamico**

|Range("A1").Value = "Reporte Mensual para " \& MiMes \& " de " \& MiAnio \& \_<br />                   " en la Región " \& MiRegion|
|-|



**Resultado: "Reporte Mensual para enero de 2016 en la Region Este"**



**Desglose pieza por pieza**



|**Pieza**|**Aporta**|
|-|-|
|**"Reporte Mensual para "**|Texto fijo con espacio al final|
|**\& MiMes**|**enero**|
|**\& " de "**|texto fijo con espacios|
|**\& MiAnio**|**2016**|
|**\& " en la Region "**|Texto fijo con espacios|
|**\& MiRegion**|**Este**|



El **\_** al final de línea es continuación de línea — corte visual, no lógico.



#### **Código final de AgregarComentario() - solo A1 por ahora**

|Private Sub AgregarComentario()<br /><br />    **Dim** MiMes    **As String**    'Retiene el mes del reporte<br />    **Dim** MiAnio   **As String**    'Retiene el año del reporte<br />    **Dim** MiRegion **As String**    'Retiene la región del reporte<br /><br />    MiHojaOrigen = ActiveSheet.Name  'Eliminar luego<br /><br />    MiMes    = MonthName(Month(Sheets(MiHojaOrigen).Range("B3").Value))<br />    MiAnio   = Year(Sheets(MiHojaOrigen).Range("B3").Value)<br />    MiRegion = Sheets(MiHojaOrigen).Range("C7").Value<br /><br />    Range("A1").Value = "Reporte Mensual para " \& MiMes \& " de " \& MiAnio \& \_<br />                        " en la Región " \& MiRegion<br />    Range("A1").**Select<br />**    **With** Selection.Font<br />        .Name = "Calibri"<br />        .Size = 14<br />        .Strikethrough = False<br />        .Superscript = False<br />        .Subscript = False<br />        .OutlineFont = False<br />        .Shadow = False<br />        .Underline = xlUnderlineStyleNone<br />        .ThemeColor = xlThemeColorLight1<br />        .TintAndShade = 0<br />        .ThemeFont = xlThemeFontMinor<br />    **End With<br />**    Selection.Font.Bold = True<br />    **With** Selection.Font<br />        .Color = -11489280<br />        .TintAndShade = 0<br />    **End With<br /><br />End Sub**|
|-|



#### **Resultado en Excel**

|**Celda**|**Contenido generado**|
|-|-|
|A1|**Reporte Mensual para enero de 2016 en la Region Este**|



&#x09;**Pendiente:** Contenido dinamico de A2, A3 y A4 - próximas lecciones.







































### **338. Comentarios - Obtener Datos de la Hoja Actual en VBA**

Se construye el string para A2 y se conecta **AgregarComentario()** al flujo principal eliminando el atajo temporal **MiHojaOrigen**.



#### **Cambio estructural - eliminar el atajo temporal**

En la lección anterior, **AgregarComentario()** tenia esta linea privisional:

|MiHojaOrigen = ActiveSheet.Name  'Eliminar luego|
|-|



En esta lección se elimina. Ahora **MiHojaOrigen** ya viene cargada

por **CapturarLaInformacion(),** que se ejecuta antes en el flujo principal.



**AgregarComentario** se agrega a **ReporteMensualPorRegion():**

|**Private Sub** ReporteMensualPorRegion()<br />    CapturarLaInformacion<br />    AgregarNuevaHoja<br />    GanaciaPorDia<br />    GananciaPorVentas<br />    GananciaPorCategria<br />    AgregarComentario      '← nuevo<br />**End Sub**|
|-|



#### **String para A2 - primer intento (sin formato de moneda)**

|Range("A2").Value = "La ganancia total para " \& MiMes \& " de " \_<br />                 \& MiAnio \& " en la región " \& MiRegion \& " fue de " \_<br />                 \& Range("B22").End(xlDown).Value|
|-|



**Como se obtiene el importe**

|**Parte**|**Que hace**|
|-|-|
|**Range("B22")**|Celda de inicio -  encabezado "Suma de Ganancia" de la tabla por vendedor|
|**.End(xlDown)**|Baja hasta la última celda con datos (equivale a Ctrl + ↓)|
|**.Value**|Toma el valor numero de esa celda - el Total general|



&#x09;**Range("B22").End(xlDown)** llega dinámicamente al Total general

&#x09;sin importar cuántas filas tenga la tabla.



**Resultado (sin formato)**

|A2: La ganancia total para enero de 2016 en la región Este fue de 6164,33|
|-|



El número es correcto pero le falta el símbolo de moneda.



#### **Corrección - agregar formato de moneda con Format()**



|Range("A2").Value = "La ganancia total para " \& MiMes \& " de " \_<br />                 \& MiAnio \& " en la región " \& MiRegion \& " fue de " \_<br />                 \& Format(Range("B22").End(xlDown).Value, "$0.00")|
|-|





#### **Que hace Format(valor, formato)**

|**Parametro**|**Ejemplo**|**Resultado**|
|-|-|-|
|valor|**6164.33**|numero crudo|
|**"$0.00"**|Formato moneda|**"$6164,33"**|



&#x09;Cambiá **"$0.00"** por **"€0.00"** o **"£0.00"** según tu moneda local.

&#x09;Format() convierte el número en texto con el símbolo incluido.





#### **Codigo final de AgregarComentario() - A1 y A2**

|**Private Sub** AgregarComentario()<br /><br />    **Dim** MiMes    **As String**    'Retiene el mes del reporte<br />    **Dim** MiAnio   **As String**    'Retiene el año del reporte<br />    **Dim** MiRegion **As String**    'Retiene la región del reporte<br /><br />    MiMes    = MonthName(Month(Sheets(MiHojaOrigen).Range("B3").Value))<br />    MiAnio   = Year(Sheets(MiHojaOrigen).Range("B3").Value)<br />    MiRegion = Sheets(MiHojaOrigen).Range("C7").Value<br /><br />    Range("A1").Value = "Reporte Mensual para " \& MiMes \& " de " \& MiAnio \& \_<br />                        " en la Región " \& MiRegion<br /><br />    Range("A2").Value = "La ganancia total para " \& MiMes \& " de " \_<br />                     \& MiAnio \& " en la región " \& MiRegion \& " fue de " \_<br />                     \& Format(Range("B22").End(xlDown).Value, "$0.00")<br /><br />    Range("A1").Select<br />    With Selection.Font<br />        .Name = "Calibri"<br />        .Size = 14<br />        .Strikethrough = False<br />        .Superscript = False<br />        .Subscript = False<br />        .OutlineFont = False<br />        .Shadow = False<br />        .Underline = xlUnderlineStyleNone<br />        .ThemeColor = xlThemeColorLight1<br />        .TintAndShade = 0<br />        .ThemeFont = xlThemeFontMinor<br />    End With<br />    Selection.Font.Bold = True<br />    With Selection.Font<br />        .Color = -11489280<br />        .TintAndShade = 0<br />    End With<br /><br />End Sub|
|-|





#### **Pendiente**

A3 y A4 siguen sin contenido dinamico

El formato negrita de palabras especificas dentro del texto se trabaja en la prox lección.

















































### **339. Comentarios - Dar Formato Negrita a una Palabra en VBA**

Dos temas en esta lección: corrección de un bug en **GananciaPorCategoria(),**

y aprendizaje de cómo aplicar negrita a una palabra específica dentro de una celda.



#### **Corrección de bug - etiqueta de la tabla de categorías**

En **GananciaPorCategoria(),** la etiqueta del encabezado decía "Vendedor" en lugar

de "Categoría". Se corrige la línea:



|'Cambiar la etiqueta<br />ActiveSheet.PivotTables("GananciaPorCategoria").CompactLayoutRowHeader = "Categoría"|
|-|





#### **Strings completados para A3 y A4**

Se agregan los dos comentarios restantes a **AgregarComentario().** El patron es igual al de A1 y A2: texto fijo concatenado con variables y rangos.



|'Construye la String para comentario de A3<br />Range("A3").Value = "El vendedor con mejor desempeño fue " \_<br />                 \& Range("A23").Value \& ", alcanzando una ganancia de " \_<br />                 \& Format(Range("B23").Value, "$0.00")<br /><br />'Construye la String para comentario de A4<br />Range("A4").Value = "La categoría que generó más ganancias fue " \_<br />                 \& Range("D23").Value \& ", logrando una ganancia de " \_<br />                 \& Format(Range("E23").Value, "$0.00")|
|-|



**Por qué A23, B23, D23 y E23**

Las tablas dinámicas se insertaron en posiciones fijas:

* Tabla por vendedor -> desde **A22.** El primer registro (mejor vendedor) siempre queda en **A23 / B23.**
* Tabla por categoría -> desde **D22.** El primer registro (mejor categoría) siempre queda en **D23/E23**



Como ambas tablas están ordenadas de mayor a menor, la fila 23 siempre

contiene el valor más alto — sin necesidad de buscarlo dinámicamente.





#### **Como aplicar negrita a una palabra - técnica con Characters**

**El problema**

No se puede poner en negrita solo una parte de la celda asignando **Selection.Font-Bold = True -** eso afecta **toda** la celda.



Para negrita parcial, VBA usa el objeto **Characters,** que permite seleccionar un rango de caracteres por posición dentro del texto de la celda.



**Como se descubrió el código - grabar una macro auxiliar**

Se grabo una macro llamada **Negrita** que seleccionaba la palabra "total" en la celda A2 y le aplicaba negrita manualmente.



El grabador genero **3 bloques "with ActiveCell.Characters(...).Font:**

|**Bloque**|**Start**|**Length**|**ForntStyle**|
|-|-|-|-|
|1|1|12|**"Normal" -** todo antes de "total"|
|2|13|5|**"Negrita" -** la palabra "total"|
|3|18|53|**"Normal" -** todo después de "total"|



Solo el bloque 2 es util. Los bloques 1 y 3 son redudnates (ya son Normal por defecto)



#### **Codigo limpio extraído**

Eliminando los bloques redundantes y simplicando el **With** a una sola linea:

|ActiveCell.Characters(Start:=13, Length:=5).Font.FontStyle = "Negrita"|
|-|



**Desglose de la línea**

|**Parte**|**Que hace**|
|-|-|
|**ActiveCell**|La celda activa en ese momento|
|**.Characters(Start:=13, Lenth:=5)**|Selecciona 5 caracteres a partir del carácter 13|
|**.Font.FontStyle = "Negrita"**|Aplica negrita solo a esos caracteres|



**Ejemplo concreto — celda A2**

|L  a     g  a  n  a  n  c  i  a     t  o  t  a  l  ...<br />1  2  3  4  5  6  7  8  9  10 11 12 13 14 15 16 17|
|-|



"total" empieza en la posición 13 y tiene 5 caracteres -> **Start:=13, Lenth:= 5**



#### **Limite de esta técnica - por que no sirve para palabras**

Para "total" funciona porque su posición en el string es siempre la misma.



Pero para palabras como el mes (**MiMes),** el nombre del vendedor(**Range("A23")** o la categoría (**Range("D23")),** la posición:



* "enero" tiene 5 letras, "noviembre" tiene 9 -> **Start** cambia cada mes.
* "Ash Jenkins" tiene 11 letras, "Annette Dawson" tiene 14 -> **Start** cambia.



Para encontrar dinámicamente donde empieza una palabra dentro de un string, se necesita la función **InStr() -** que se trabaja en la próxima lección.



|Private Sub AgregarComentario()<br /><br />    Dim MiMes    As String    'Retiene el mes del reporte<br />    Dim MiAnio   As String    'Retiene el año del reporte<br />    Dim MiRegion As String    'Retiene la región del reporte<br /><br />    MiMes    = MonthName(Month(Sheets(MiHojaOrigen).Range("B3").Value))<br />    MiAnio   = Year(Sheets(MiHojaOrigen).Range("B3").Value)<br />    MiRegion = Sheets(MiHojaOrigen).Range("C7").Value<br /><br />    'Construye la String para comentario de A1<br />    Range("A1").Value = "Reporte Mensual para " \& MiMes \& \_<br />                        " de " \& MiAnio \& " en la Región " \& MiRegion<br /><br />ActiveCell.Characters(Start:=13, Length:=5).Font.FontStyle = "Negrita"<br /><br />    'Construye la String para comentario de A2<br />    Range("A2").Value = "La ganancia total para " \& MiMes \& " de " \_<br />                     \& MiAnio \& " en la región " \& MiRegion \& " fue de " \_<br />                     \& Format(Range("B22").End(xlDown).Value, "$0.00")<br /><br />    'Construye la String para comentario de A3<br />    Range("A3").Value = "El vendedor con mejor desempeño fue " \_<br />                     \& Range("A23").Value \& ", alcanzando una ganancia de " \_<br />                     \& Format(Range("B23").Value, "$0.00")<br /><br />    'Construye la String para comentario de A4<br />    Range("A4").Value = "La categoría que generó más ganancias fue " \_<br />                     \& Range("D23").Value \& ", logrando una ganancia de " \_<br />                     \& Format(Range("E23").Value, "$0.00")<br /><br />    Range("A1").Select<br />    With Selection.Font<br />        .Name = "Calibri"<br />        .Size = 14<br />        .Strikethrough = False<br />        .Superscript = False<br />        .Subscript = False<br />        .OutlineFont = False<br />        .Shadow = False<br />        .Underline = xlUnderlineStyleNone<br />        .ThemeColor = xlThemeColorLight1<br />        .TintAndShade = 0<br />        .ThemeFont = xlThemeFontMinor<br />    End With<br />    Selection.Font.Bold = True<br />    With Selection.Font<br />        .Color = -11489280<br />        .TintAndShade = 0<br />    End With<br /><br />End Sub|
|-|
||



#### **Resultado en Excel**

|**Celda**|**Contenido**|
|-|-|
|A1|Reporte Mensual para enero de 2016 en la Región Este|
|A2|La ganancia total para enero de 2016 en la región Este fue de $6164,33|
|A3|El vendedor con mejor desempeño fue Ash Jenkins, alcanzando una ganancia de $1476,27|
|A4|La categoría que generó más ganancias fue Vestimenta, logrando una ganancia de $3642,65|





#### **Pendiente**

Aplicar negrita a palabras dinámicas (mes, vendedor, categoría, importe).

Para eso se necesita **InStr()** — próxima lección.













































### **340. Comentarios - Usar INSTR para Encontrar Palabras en VBA**

El problema de la lección anterior: **Characters(Start:=13, Length:=5)** funciona

para palabras en posición fija, pero no para palabras dinámicas como el mes,

el vendedor o la categoría. Esta lección enseña a encontrar su posición

automáticamente usando **InStr().**

\---

#### **El problema - posicion fina no funciona con palabras dinamicas**

Para "total" en A2, la posición siempre es la misma → Start:=13 funciona.
Para MiMes ("enero", "mayo", "noviembre"), la posición cambia según
qué tan largo sea el texto que lo precede. Start no puede ser un número fijo.



\---

**La solución — función InStr()**

**InStr()** busca una palabra dentro de un string y devuelve la posición

donde comienza. Si no la encuentra, devuelve **0.**



**Sintaxis**

|InStr(inicio, dondebusc, quebuscar, tipocomparacion)|
|-|

|**Parametro**|**Que es**|**Ejemplo**|
|-|-|-|
|**Inicio**|Posicion desde donde empezar a buscar|1|
|**dondeBuscar**|El string donde se busca|**Range("A2").Value**|
|**queBuscar**|La palabra a encontrar|**MiMes**|
|**tipoComparacion**|Como comparar|**vbTextCompare**|



**vbTextCompare** ignora mayúsculas/minúsculas — es la opción más segura

para este caso. Las otras opciones son **vbBinaryCompare** y **vbDatabaseCompare**



\---

**Demo completa — InstringDemo()**

**Paso 1 - encontrar la posición con InStr()**

|Sub InstringDemo()<br /><br />    MiMes = "enero"<br /><br />    X = InStr(1, Range("A2").Value, MiMes, vbTextCompare)<br /><br />End Sub|
|-|



Al ejecutar con F8, **X** contiene **24 -** la posición donde comienza "enero" en A2.

|La ganancia total para enero de 2016...<br />                       ^<br />                    posición 24|
|-|



**Paso 2 - reemplazar el numero fijo por InStr()**

Antes (hardcodeado):

|Range("A2").Characters(Start:=24, Length:=5).Font.FontStyle = "Negrita"|
|-|



Después (dinámica en **Start):**

|Range("A2").Characters \_<br />    (Start:=InStr(1, Range("A2").Value, MiMes, vbTextCompare) \_<br />    , Length:=5).Font.FontStyle = "Negrita"|
|-|



**Paso 3 — hacer el Length también dinámico con Len()**

**Length:=5** funciona para "enero" (5 letras), pero no para "noviembre" (9 letras).

Se usa **Len()** para calcular el largo de la variable automáticamente:

|Y = Len(MiMes)|
|-|



Al ejecutar, **Y** contiene \*\*5 (\*\*largo de "enero")

Se reemplaza el **5** fijo por **Len(MiMes):**

|Range("A2").Characters \_<br />    (Start:=InStr(1, Range("A2").Value, MiMes, vbTextCompare) \_<br />    , Length:=Len(MiMes)).Font.FontStyle = "Negrita"|
|-|



**Codigo final de la demo**

|Sub InstringDemo()<br /><br />    MiMes = "enero"<br />    Y = Len(MiMes)<br /><br />    X = InStr(1, Range("A2").Value, MiMes, vbTextCompare)<br /><br />    Range("A2").Characters \_<br />        (Start:=InStr(1, Range("A2").Value, MiMes, vbTextCompare) \_<br />        , Length:=Len(MiMes)).Font.FontStyle = "Negrita"<br /><br />End Sub|
|-|



**Resultado:** la palabra "enero" en A2 queda en negrita,

sin importar su posición ni longitud.



\---

**Resumen de funciones aprendidas**

|Función|Que hace|Ejemplo|Resultado|
|-|-|-|-|
|**InStr(1, texto, buscar, vbTextCompare)**|Devuelve la posición donde empieza la palabra buscada|**InStr(1, "La ganancia total para enero", "enero", vbTextCompare)**|**24**|
|**Len(variable)**|Devuelve el largo en caractetes de una variable|**Len("enero")**|**5**|



\---

**Pendiente**

Aplicar **InStr()** y **Len()** a todas las palabras dinámicas del reporte

(mes, año, región, vendedor, importe, categoría) — próxima lección.











































### **341. Comentarios - Seleccionar las Palabras a Formatear (y un detalle)**

Se aplica **InStr()** y **Len()** a todas las palabras dinámicas de A2, A3 y A4

para ponerlas en negrita. Se trabaja un detalle importante con los importes de moneda.



**---**

**Patron general para negrita dinámica**

Para cada palabra que se quiere poner en negrita dentro de una celda:

|Range("Ax").Characters \_<br />    (Start:=InStr(1, Range("Ax").Value, PALABRA, vbTextCompare), \_<br />    Length:=Len(PALABRA)) \_<br />    .Font.FontStyle = "Negrita"|
|-|



* **Start -> InStr()** encuentra donde empieza la palabra
* **Lenght -> Len()** mide cuantos caracteres tiene
* **PALABRA ->** puede ser una variable (**MiMes)** o un rango (**Range(A23").Value)**



**---**

#### **A2 — negrita en mes, año, región y ganancia**

|'Construye la String para comentario de A2<br />Range("A2").Value = "La ganancia total para " \& MiMes \& " de " \_<br />                 \& MiAnio \& " en la región " \& MiRegion \& " fue de " \_<br />                 \& Format(Range("B22").End(xlDown).Value, "$0.00")<br /><br />'Pone en negrita el mes<br />Range("A2").Characters(Start:=InStr(1, Range("A2").Value, \_<br />    MiMes, vbTextCompare), Length:=Len(MiMes)) \_<br />    .Font.FontStyle = "Negrita"<br /><br />'Pone en negrita el año<br />Range("A2").Characters(Start:=InStr(1, Range("A2").Value, \_<br />    MiAnio, vbTextCompare), Length:=Len(MiAnio)) \_<br />    .Font.FontStyle = "Negrita"<br /><br />'Pone en negrita la región<br />Range("A2").Characters(Start:=InStr(1, Range("A2").Value, \_<br />    MiRegion, vbTextCompare), Length:=Len(MiRegion)) \_<br />    .Font.FontStyle = "Negrita"<br /><br />'Pone en negrita las ganancias<br />Range("A2").Characters(Start:=InStr(1, Range("A2").Value, \_<br />    Format(Range("B22").End(xlDown).Value, "$0.00"), vbTextCompare), \_<br />    Length:=Len(Format(Range("B22").End(xlDown).Value, "$0.00"))) \_<br />    .Font.FontStyle = "Negrita"|
|-|



**Detalle importante — el importe de moneda**

Para la ganancia NO se usa **.Value** directamente como palabra a buscar. Se usa **Format(..., "$0.00")** tanto en **InStr** como en **Len.**



|**Si se usa...**|**Resultado**|
|-|-|
|**Range("B22").End(xlDown).Value**|Busca **6164.33** -> no encuentra el símbolo **$** -> moneda sin negrita|
|**Format(Range("B22").End(xlDown).Value, "$0.00")**|Busca **$6164.33** -> Encuentra exactamente el string que aparece en la celda -> moneda en negrita ✓|



La clave: lo que se busca con **InStr** debe coincidir **exactamente** con

el texto tal como quedó escrito en la celda.







**-----**

#### **A3 - negrita en vendedor y ganancia**

Para el vendedor no hay variable - se usa directamente el rango **Range("A23").Value.**



|'Construye la String para comentario de A3<br />Range("A3").Value = "El vendedor con mejor desempeño fue " \_<br />                 \& Range("A23").Value \& ", alcanzando una ganancia de " \_<br />                 \& Format(Range("B23").Value, "$0.00")<br /><br />'Pone en negrita el mejor vendedor<br />Range("A3").Characters(Start:=InStr(1, Range("A3").Value, \_<br />    Range("A23").Value, vbTextCompare), Length:=Len(Range("A23").Value)) \_<br />    .Font.FontStyle = "Negrita"<br /><br />'Pone en negrita la ganancia<br />Range("A3").Characters(Start:=InStr(1, Range("A3").Value, \_<br />    Format(Range("B23").Value, "$0.00"), vbTextCompare), \_<br />    Length:=Len(Format(Range("B23").Value, "$0.00"))) \_<br />    .Font.FontStyle = "Negrita"|
|-|





#### **A4 - negrita en categoría y ganancia**



|'Construye la String para comentario de A4<br />Range("A4").Value = "La categoría que generó más ganancias fue " \_<br />                 \& Range("D23").Value \& ", logrando una ganancia de " \_<br />                 \& Format(Range("E23").Value, "$0.00")<br /><br />'Pone en negrita la mejor categoría<br />Range("A4").Characters(Start:=InStr(1, Range("A4").Value, \_<br />    Range("D23").Value, vbTextCompare), Length:=Len(Range("D23").Value)) \_<br />    .Font.FontStyle = "Negrita"<br /><br />'Pone en negrita la ganancia<br />Range("A4").Characters(Start:=InStr(1, Range("A4").Value, \_<br />    Format(Range("E23").Value, "$0.00"), vbTextCompare), \_<br />    Length:=Len(Format(Range("E23").Value, "$0.00"))) \_<br />    .Font.FontStyle = "Negrita"|
|-|





#### **Resultado en Excel**

|**Celda**|**Contenido con negrita**|
|-|-|
|A2|La ganancia total para enero de **2016** en la región Este fue de **$6164,33**|
|A3|El vendedor con mejor desempeño fue **Ash Jenkins,** alcanzando una ganancia de **$1476,27**|
|A4|La categoría que genero mas ganancias fue **Vestimenta,** logrando una ganancia de **$3642,65**|



#### **Logica de ejecución dentro de AgregarComentario()**

Para cada celda el orden es:



* Escribir el string completo con **.Value**
* Aplicar negrita a cada palabra dinámica con **Characters** + **InStr** + **Len**



|A1 → escribir texto (formato se hace en la próxima lección)<br />A2 → escribir → negrita mes → negrita año → negrita región → negrita ganancia<br />A3 → escribir → negrita vendedor → negrita ganancia<br />A4 → escribir → negrita categoría → negrita ganancia|
|-|



#### **Pendiente**

* Formato de titulo A1 (negrita, color, tamaño) - próxima lección
* Grafico de torta - lección siguiente

































































### **342. Comentarios - Dar Formato al Título en VBA**

Se limpia y simplifica el bloque de formato del titulo A1, recuperando el código de backup **Mod\_CodigoOriginal** y eliminando las líneas redundantes.



**Contexto**

El bloque de formato para A1 ya existía — fue grabado en la lección 325

junto con el esqueleto de la macro. Estaba en **Mod\_CodigoOriginal** como backup.



En lugar de reescribirlo, se copia desde allí y se pega en **AgregarComentario(),**

justo después de construir el string de A1.



#### **Codigo original recuperado de backup (antes de limpiar)**

|Range("A1").Select<br />**With** Selection.Font<br />    .Name = "Calibri"<br />    .Size = 14<br />    .Strikethrough = False<br />    .Superscript = False<br />    .Subscript = False<br />    .OutlineFont = False<br />    .Shadow = False<br />    .Underline = xlUnderlineStyleNone<br />    .ThemeColor = xlThemeColorLight1<br />    .TintAndShade = 0<br />    .ThemeFont = xlThemeFontMinor<br />\*\*End With<br />\*\*Selection.Font.Bold = True<br />**With** Selection.Font<br />    .Color = -11489280<br />    .TintAndShade = 0<br />**End With**|
|-|



#### **Código Limpio - solo las líneas necesarias**

Se eliminan todas las propiedades con valores por defecto.

Solo se conversan las 3 propiedades que realmente cambian algo:

|'Agregar formato a A1<br />Range("A1").**Select<br />With** Selection.Font<br />    .Size = 14<br />    .Bold = True<br />    .Color = -11489280<br />**End With**|
|-|



**Lineas eliminadas y por que**



|**Linea eliminada**|**Razon**|
|-|-|
|**.Name = "Calibri"**|Ya es la fuente por defecto|
|**.Strikethrough = False**|Valor por defecto|
|**.Supersrctipt = False**|Valor por defecto|
|**.Subscript = False**|Valor por defecto|
|**.OutLineFont = False**|Valor por defecto|
|**.Shadow = False**|Valor por defecto|
|**.Underline = xlUnderlineStyleNone**|Valor por defecto|
|**.ThemeColor = xlThemeColorLight1**|Valor por defecto|
|**.TinAndShade= 0**|Valor por defecto (aparece dos veces)|
|**.ThemeFont = xlThemeFontMinor**|Valor por defecto|
|**Selection.Font.Bold = True** (fuera del Width)|Se fusiono dentro de **With**|
|Segundo bloque **With Selection.Font**|Se fusiono todo en un solo **With**|



&#x09;**Regla:** si el grabador escribe una propiedad con su valor por defecto,

&#x09;es seguro eliminarla. El resultado es idéntico.







#### **Posición en AgregarComentario()**

El bloque de formato se ubica justo después de construir el string de A1 y antes de construir A2:



|'Construye la String para comentario de A1<br />Range("A1").Value = "Reporte Mensual para " \& MiMes \& \_<br />                    " de " \& MiAnio \& " en la Región " \& MiRegion<br /><br />'Agregar formato a A1<br />Range("A1").**Select<br />With** Selection.Font<br />    .Size = 14<br />    .Bold = True<br />    .Color = -11489280<br />**End With<br /><br />**'Construye la String para comentario de A2<br />Range("A2").Value = ...|
|-|



#### **Resultado final en Excel**

|**Celda**|**Aspecto**|
|-|-|
|A1|**Reporte Mensual para enero de 2016 en la Region Este -** tamaño 14, negrita, color verde|
|A2|La ganancia total para **enero** de **2016** en la region **Este** fue de **$6164,33**|
|A3|El vendedor con mejor desempeño fue **Ash Jenkins,** alcanzando una ganancia de **$1476,27**|
|A4|La categoría que genero mas ganancias fue **Vestimenta,** logreando una ganancia de **$3642,65**|





#### **Pendiente**

* Agregar grafico de torta - próxima lección
* Corregir el tamaño del grafico de barras que quedo fuera del area de impresión





























### **343. Agregar un Gráfico Circular en VBA**

Se crea la subrutina GraficoTorta() que genera un gráfico circular

a partir de la tabla de categorías y lo ubica al lado de las tablas.



**Por qué se hace al final**

El gráfico de torta necesita la tabla de categorías como origen de datos.

Como esa tabla se crea en GananciaPorCategoria(), el gráfico

debe construirse después — no al inicio con el resto del esqueleto.



#### **Paso 1 — Grabar la macro auxiliar**

Se graba **Macro4** para capturar el código de creación del gráfico:



1. Seleccionar toda la tabla de categorías (D22:E26)

2\. Insertar → Gráficos recomendados → Circular → Aceptar

3\. Clic derecho sobre el gráfico → Cortar

4\. Seleccionar celda G22 → Pegar

5\. Detener la macro



**Código grabado (Módulo 3 — antes de limpiar)**

|Sub Macro4()<br /><br />    Range("D22:E26").Select<br />    ActiveSheet.Shapes.AddChart2(251, xlPie).Select<br />    ActiveChart.SetSourceData Source:=Range("Hoja16!$D$22:$E$26")<br />    ActiveChart.Parent.Cut<br />    Range("G22").Select<br />    ActiveSheet.Paste<br /><br />End Sub|
|-|



#### **Paso 2 — Crear GraficoTorta() en Módulo 1**

Se copia el código útil de **Macro4** y se crea una sub nueva en Módulo 1.

Se eliminan las líneas innecesarias y se hacen dinámicos los valores hardcodeados.



**Líneas eliminadas y por qué**

|**Línea eliminada**|**Razon**|
|-|-|
|**Range("D22:E26").Select**|La selección manual no es necesaria — el origen se pasa directamente a **SetSourceData**|
|**Source:=Range("Hoja16!$D$22:$E$26")**|Hardcodeado — se reemplaza por **CurrentRegion**|



#### **Paso 3 - Hace dinamico el origen de datos**

El origen hardcodeado **"Hoja16!$D$22:$E$26"** se reemplaza por:

|Source:=Range(Range("D22").CurrentRegion.Address)|
|-|

|**Parte**|**Que hace**|
|-|-|
|**Range("D22")**|Punto de partida — celda inicial de la tabla de categorías|
|**.CurrentRegion**|Detecta automáticamente toda la región contigua con datos|
|**.Address**|Devuelve la dirección como string (**"$D$22:$E$26")**|
|**Range(...)**|Convierte ese string en un rango que SetSourceData puede usar|



&#x09;Se usa el mismo patron que **MiInfoTabla** en **CapturarLaInformacion().**





#### **Paso 4 - Asignar nombre fijo al grafico**

Se aplica el mismo patrón de **GanaciaPorDia():**



|ActiveChart.Parent.Name = "GraficoTorta"|
|-|



Debe ir **despes** de crear el grafico y **antes** de cortarlo.



#### **Paso 5 - Dimensionar el grafico**

Se reutiliza el patrón de dimensionado de **GanaciaPorDia(),**

pero con las columnas y filas donde debe quedar el gráfico de torta:



|'Dimensiona el gráfico<br />ActiveSheet.Shapes("GraficoTorta").Width  = Range("g:i").Width<br />ActiveSheet.Shapes("GraficoTorta").Height = Range("a22:a33").Height|
|-|

|**Dimension**|**Referencia**|**Motivo**|
|-|-|-|
|Ancho|Range("g:i").Width|El grafico ocupa de la columna G a la I|
|Alto|Range("a22:a33").Height|El gráfico ocupa desde la fila 22 a la 33|







#### **Codigo final de GraficoTorta()**



|**Sub** GraficoTorta()<br /><br />    'Creación Gráfico de torta<br />    ActiveSheet.Shapes.AddChart2(251, xlPie).Select<br />    ActiveChart.SetSourceData Source:=Range(Range("D22") \_<br />        .CurrentRegion.Address)<br /><br />    'Cambia el nombre del gráfico<br />    ActiveChart.Parent.Name = "GraficoTorta"<br /><br />    'Reubicar el gráfico<br />    ActiveChart.Parent.Cut<br />    Range("G22").Select<br />    ActiveSheet.Paste<br /><br />    'Dimensiona el gráfico<br />    ActiveSheet.Shapes("GraficoTorta").Width  = Range("g:i").Width<br />    ActiveSheet.Shapes("GraficoTorta").Height = Range("a22:a33").Height<br /><br />**End Sub**|
|-|



#### **Registro en ReporteMensualPorRegion()**

|Private Sub ReporteMensualPorRegion()<br />    CapturarLaInformacion<br />    AgregarNuevaHoja<br />    GanaciaPorDia<br />    GananciaPorVentas<br />    GananciaPorCategria<br />    AgregarComentario<br />    GraficoTorta          '← nuevo<br />End Sub|
|-|



**Resultado en Excel**

El gráfico circular queda ubicado desde G22 hasta aproximadamente I33,

al lado de las dos tablas dinámicas, mostrando la distribución de

ganancia por categoría (Vestimenta, Hogar, Comestibles).



**Pendiente**

Ajustes visuales al gráfico de torta (título, etiquetas) — próxima lección.



























### **344. Ajustes Finales al Gráfico en VBA**

Se agregan 4 ajustes estéticos al gráfico de torta grabando macros auxiliares

y extrayendo solo las líneas útiles de cada una.



**Los 4 ajustes a realizar**

|#|**Ajuste**|**Que cambia**|
|-|-|-|
|1|Titulo|"Total" → "División por Categorías"|
|2|Etiquetas de datos|Sin etiquetas → valores visibles en el gráfico|
|3|Posición de etiquetas|Dentro del gráfico → fuera (extremo externo)|
|4|Botones de campo|Ocultar los botones "Suma de Ganancia" y "Categoría"|



**Ajuste 1 - cambiar el titulo**

**Macro auxiliar grabada (Macro5 — antes de limpiar)**

|ActiveSheet.ChartObjects("GraficoTorta").Activate<br />ActiveChart.ChartTitle.Select<br />ActiveChart.ChartTitle.Text = "División por Categorías"<br />Selection.Format.TextFrame2.TextRange.Characters.Text = "División por Categorías"<br />With Selection.Format.TextFrame2.TextRange.Characters(1, 23).ParagraphFormat<br />    .TextDirection = msoTextDirectionLeftToRight<br />    .Alignment = msoAlignCenter<br />End With<br />' ... +20 líneas de formato de fuente ...|
|-|



**Línea útil extraída**

|'Cambiar título<br />ActiveChart.ChartTitle.Text = "División por Categorías"|
|-|



&#x09;**ActiveChart** sigue siendo el gráfico activo porque fue el último en manipularse.

&#x09;No se necesita activarlo de nuevo.





**Ajuste 2 — Agregar etiquetas de datos**

**Macro auxiliar grabada (Macro9 - antes de limpiar)**

|ActiveSheet.ChartObjects("GraficoTorta").Activate<br />ActiveChart.FullSeriesCollection(1).Select<br />ActiveChart.FullSeriesCollection(1).ApplyDataLabels|
|-|





**Linea util extraida**

|'Agregar etiquetas<br />ActiveChart.FullSeriesCollection(1).ApplyDataLabels|
|-|

|**Parte**|**Que hace**|
|-|-|
|**FullSeriesCollection(1)**|Referencia a la primera (y unica) series de dato del grafico|
|**.ApplyDataLabels**|Agrega etiquetas con los valores numéricos a cada sector|







**Ajuste 3 - Reubicar etiquetas al exterior**

Las etiquetas por defecto quedan dentro del grafico y tapan los sectores. Se graba **Macro10** para cambiar la posición a **xlLabelPositionOutsideEnd**























### **345. Poniendo Todo Junto — 4 min**

### **346. ACTIVIDAD PRÁCTICA #5 - Automatizando Reportes — 1 min**

