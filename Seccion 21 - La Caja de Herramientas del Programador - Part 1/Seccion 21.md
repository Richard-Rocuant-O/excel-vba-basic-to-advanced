###### **280. Meta del Dia 21**

**Regla del programador n4:** Lleva un libro de macros



1. Variables **(en esta sección veremos este)**
2. Loops **(en esta sección veremos este)**
3. Pruebas Logicas **(en esta sección veremos este)**
4. Calculos
5. Cajas de texto
6. Arrays















































###### **281. Variables - Variables Locales en VBA: Mod\_10\_NivelLocal.txt**



|**Sub Sub1()<br /><br />**    'variable declarada a nivel local (ya que está declarada dentro de una subrutina)<br />    Dim strMyString As String<br /> <br />    'Selecciona la hoja Sh1Local (nombre vb)<br />    Sh1Local.Select<br />    'Selecciona A1<br />    Range("A1").Select<br /> <br />    'Limpia la columna C<br />    Range("C:C").ClearContents<br /> <br />    'Lee el valor de un rango específico<br />    strMyString = Range("A1").Value<br /> <br />    'Escribe el valor de la variable en el rango especificado<br />    Range("C1").Value = strMyString<br /><br />    'Llama a la subrutina Sub2<br />    Sub2<br /> <br />**End Sub<br /><br />Sub Sub2()<br /><br />**    'Escribe el valor de la variable en el rango especificado<br />    Range("C3").Value = strMyString<br /><br />**End Sub**|
|-|



**Nuevo:** Click derecho -> agregar inspección -> damos a "aceptar"

Podemos ver la propiedad de nueva variable: "strMyString"

















































###### **282. Variables - Variables Locales con Atajos en VBA: Mod\_10\_NivelLocal.txt**



|Sub Sub1()<br /><br />    'variable declarada a nivel local (ya que está declarada dentro de una subrutina)<br />    Dim strMyString As String<br /> <br />    'Selecciona la hoja Sh1Local (nombre vb)<br />    Sh1Local.Select<br />    'Selecciona A1<br />    Range("A1").Select<br /> <br />    'Limpia la columna C<br />    Range("C:C").ClearContents<br /> <br />    'Lee el valor de un rango específico<br />    strMyString = Range("A1").Value<br /> <br />    'Escribe el valor de la variable en el rango especificado<br />    Range("C1").Value = strMyString<br /><br />    'Llama a la subrutina Sub2<br />    **Sub2 (strMyString)<br />** <br />End Sub<br /><br />Sub Sub2**(strMyString)<br /><br />**    'Escribe el valor de la variable en el rango especificado<br />    Range("C3").Value = strMyString<br /><br />End Sub<br />|
|-|



**Ahora strMyString no pierde su valor (viaja desde sub 1 ha sub2)**









































###### **283. Variables - Variables a Nivel del Modulo en VBA: Mod\_20\_NivelModulo.txt \& Mod\_30\_Anexo\_Mod20.txt**





|'Demo #3 - Una variable simple a "Nivel del Módulo"<br /><br />'Las variables a nivel del módulo son declaradas en el "Area General de Declaraciones" (ANTES de la primera Sub en el módulo)<br />'Puede ser usada por todas las Subs del módulo<br />'Declaración: Dim<br />'Alcance: Solo disponible en el MÓDULO en el cual fue declarada<br />'Duración: Es retenida en la memoria hasta que:<br />'           Se cierra el libro<br />'           Se presiona "Stop" en el panel VBA<br />'           Se agregue una nueva Sub al módulo<br />'           Se llega a la declaración "End"<br /><br />'Declaración de la variable a Nivel del Módulo (declarada ANTES de la primera Subrutina)<br />**Dim strMyString2 As String<br /><br />Sub Sub1()<br />** <br />    'Selecciona la hoja Sh2Modulo (nombre vb)<br />    Sh2Modulo.Select<br />    'Selecciona A1<br />    Range("A1").Select<br /> <br />    'Limpia el contenido de la columna C<br />    Range("C:C").ClearContents<br /> <br />    'Lee el valor del rango específico<br />    strMyString2 = Range("A1").Value<br /> <br />    'Escribe el valor de la variable en el rango especificado<br />    Range("C1").Value = strMyString2<br /><br />    'Llama a la Subrutina Sub2<br />    Sub2<br /><br />    'Llama a la Subrutina Sub3<br />    Sub3<br /><br />End Sub<br /><br />**Sub Sub2()<br /><br />**    'Escribe el valor de la variable en el rango especificado<br />    Range("C3").Value = strMyString2<br /><br />End Sub|
|-|

|'Llamado desde Mod\_30\_NivelModulo<br /><br />Sub Sub3()<br /><br />    ''Escribe el valor de la variable en el rango especificado<br />    Range("C5").Value = strMyString2<br /><br />End Sub<br />|
|-|



**El valor de strMyString2 pierde su valor cuando llega a Sub3 (en los demás sub no)**



















































###### **284. Variables - Variables a Nivel del Modulo en VBA: Mod\_40\_NivelProyecto.txt \& Mod\_50\_Anexo\_Mod40.txt**





|'Demo #4 - Variable a Nivel del Proyecto, declarada usando "Public"<br /><br />'Las variables a nivel de proyecto se declaran en el "Area General de Declaraciones" (ANTES de la primera Sub en el módulo)<br />'Pueden usarse en todas las Subs del proyecto actual<br />'Declaración: Public<br />'Alcance: Disponibles para todas las subrutinas en el proyecto<br />'Duración: Se destruyen al llegar a End Sub EN EL MÓDULO EN QUE FUE CREADA<br /><br />'Declaración de una variable a Nivel Proyecto (declarada ANTES de la primera Subrutina)<br />**Public strMystring3 As String<br /><br />**Sub SubA()<br /> <br />    'Selecciona la hoja Sh3Proc (nombre vb)<br />    Sh3Proc.Select<br />    'Selecciona A1<br />    Range("A1").Select<br /> <br />    'Limpia la columna C<br />    Range("C:C").ClearContents<br /> <br />    'Lee el valor del rango especificado<br />    strMystring3 = Range("A1").Value<br /> <br />    'Escribe el valor de la variable en el rango especificado<br />    Range("C1").Value = strMystring3<br /><br />    'Llama a la Subrutina SubB<br />    SubB<br /><br />    'Llama a la Subrutina SubC<br />    SubC<br /><br />End Sub<br /><br />Sub SubB()<br /><br />    'Escribe el valor de la variable en el rango especificado<br />    Range("C3").Value = strMystring3<br /><br />End Sub|
|-|

|'Llamado desde Mod\_40\_NivelProyecto<br /><br />**Sub SubC()<br /><br />**    'Escribe el valor de la variable en el rango especificado<br />    Range("C5").Value = strMystring3<br /><br />**End Sub<br />**|
|-|











































###### **285. Variables - Datos Técnicos**



**VARIABLES**

**NOMBRES DE VARIABLES**

* LAS VARIABLES TIENEN LAS MISMAS CONVENCIONES QUE LAS SUBRUTINAS:
* DEBEN TENER MENOS DE 255 CARACTERES
* USAR SOLO LETRAS, NÚMEROS Y GUIONES BAJOS
* NO SE PERMITEN ESPACIOS
* NO PUEDEN COMENZAR CON UN NÚMERO





Existe un estilo de construcción del nombre de las variables (que es extraofficial) llamado el estilo Leszynski, o húngaro, que propone poner prefijos en las variables, objetos, etc. con la abreviatura del tipo de elemento que son:



* Si tienes un entero para la edad, lo llamas: nEdad (la n es de number o integer).
* Si tienes una cadena de texto para el nombre: strNombre (la str es de string).



**ALCANCE DE LAS VARIABLES**

EL ALCANCE SIGNIFICA EN QUÉ LUGARES DEL CÓDIGO PUEDES VER A UNA VARIABLE. EL ALCANCE SE DETERMINA AL DECLARAR LA VARIABLE:

* PROCEDIMIENTO: PUEDE USARSE EN LA SUB EN QUE SE DECLARÓ (DIM)
* A NIVEL MÓDULO: PUEDE USARSE EN TODO EL MÓDULO. (DIM)
* A NIVEL PÚBLICO: PUEDE USARSE EN TODO EL PROYECTO. (PUBLIC)





**VIDA ÚTIL DE LAS VARIABLES**

* **DIM LOCAL:** AL LLEGAR **END SUB** DE LA SUBRUTINA EN QUE SE DECLARÓ.
* **DIM MÓDULO:** SE DESTRUYE CUANDO: -SE CIERRA EL LIBRO.
  				   -SE PRESIONA "STOP" EN VBA.
 				   -SE AGREGA UNA SUB AL MÓDULO.
 				   -SE LLEGA A LA DECLARACIÓN END.
* **PROC PUBLIC:** AL LLEGAR A END SUB DEL MÓDULO DONDE SE DECLARÓ.



**VALORES DE LAS VARIABLES**

PARA QUE UNA VARIABLE SEA ÚTIL, ES NECESARIO ASIGNARLE UN VALOR (PONER ALGO DENTRO DE ELLA)



**PROGRAMADA ESTÁTICAMENTE:** strMiString = "Hola Mundo"

**PROGRAMADA DINÁMICAMENTE:** strMiString = Range("A1").Value





**TIPOS DE VARIABLES**



|**TIPO**|**DESCRIPCIÓN**|**OCUPA**|
|-|-|-|
|**Boolean**|TRUE o FALSE (verdadero o falso)|2 bytes|
|**Integer**|Un número entero entre -32768 y 32767|2 bytes|
|**Long**|-2,147,483,648 a 2,147,483,647|4 bytes|
|**Single**|-3.4028235E+38 hasta -1.401298E-45 para negativos|4 bytes|
|**Double**|-1.79769313486232E+308 a -4.94065645841247E-324 para negativos|8 bytes|
|**Currency**|-922,337,203,685,477.5808 a 922,337,203,685,477.5807|8 bytes|
|**Date**|1 de Enero del 100 al 31 de Diciembre del 9999|8 bytes|
|**String**|Texto|10 bytes + largo del texto|
|**Variant**|Cualquier cosa|>16 bytes|





**SINTAXIS DE LAS VARIABLES**

* **DIM X AS INTEGER:** PUEDE SER USADA LOCALMENTE O EN EL MÓDULO.
* **PUBLIC Y AS LONG:** USADA AL NIVEL DEL PROYECTO.



**PUEDES DECLARAR MÁS DE UNA VARIABLE EN LA MISMA LÍNEA:**

* **DIM X AS INTEGER, Y AS LONG** (TODAS SON DIM)
* **PUBLIC X AS INTEGER, Y AS LONG** (TODAS SON PUBLIC)





**⚠️ Una advertencia muy importante de VBA**

Como eres **Software Engineer,** este detalle te va a importar mucho porque es una "trampa" clásica de Visual Basic que no ocurre en lenguajes modernos como JavaScript o PHP:



En la línea Dim X, Y, Z As Integer, **solo la Z es Integer**. Las variables X e Y quedarían por defecto como tipo **Variant** (el tipo que más memoria consume, como vimos en la tabla anterior).



Para que todas sean del tipo que quieres, la sintaxis correcta es la que muestra tu imagen: **declarar el tipo para cada una,** separándolas por comas:

**Dim x As Integer, y As Integer**



**Comparativa rápida para tu día a día:**

* **VBA:** Dim nombre As String
* **TypeScript:** let nombre: string;
* **Laravel (PHP):** $nombre; (PHP es de tipado dinámico, aunque en versiones nuevas puedes usar string $nombre).































###### **286. Variables - Truco para Forzarte a Declarar Variables en VBA**

|**Option Explicit<br /><br />Dim X As String<br /><br />Sub SubC()<br /><br />**    X = "Hola"<br />    <br />    'Escribe el valor de la variable en el rango especificado<br />    Range("C5").Value = X<br /><br />**End Sub**|
|-|



**Option Explicit**: Te obliga que antes de correr la subritina **tengas que declarar la variable**











































###### **287. Variables - Ejecutar Macros desde Otro Libro en VBA**





En **Variables.xlsm:**

|Sub AbreUnaMacroDeOtroLibro()<br /><br />    Application.Run ("'OtroLibro.xlsx'!Módulo1.EscribirAqui")<br /><br />End Sub|
|-|



**(Nota:** El nombre del libro va con apostrofes)



**En OtroLibro.xlsm**

Insertar -> modulo -> 



|Sub EscribirAqui()<br /><br />    Range("B5").Value = "Escribí esto desdeotro libro"<br /><br />End Sub|
|-|





**Conectando los puntos**

Esta es la pieza que faltaba para entender el flujo completo. Si volvemos a la imagen anterior donde usabas **Application.Run**, el proceso funciona así:



1. **Libro A** ejecuta **Application.Run**.
2. Excel busca el Libro B (**OtroLibro.xlsx**).

3\. Dentro del **Libro B**, busca el **Módulo1** y ejecuta esta subrutina **EscribirAqui**.

4\. **Resultado:** En la celda **B5** aparecerá el texto "Escribí esto desdeotro libro".







































###### **288. Loops - Do Loop en VBA**



**Imagen 1: Bucle hasta encontrar una celda vacía**

|Sub LoopDoLoop()<br /><br />'Seleccionar la primera celda del rango<br />Range("A1").Select<br /><br />Do While ActiveCell.Value <> ""<br /><br />    ActiveCell.Offset(1, 0).Select<br /><br />Loop<br /><br />End Sub|
|-|



**Imagen 2: Bucle con condición numérica**

|Sub LoopDoLoop()<br /><br />'Seleccionar la primera celda del rango<br />Range("A1").Select<br /><br />Do While ActiveCell.Value < 20<br /><br />    ActiveCell.Offset(1, 0).Select<br /><br />Loop<br /><br />End Sub|
|-|











































###### **289. Loops - For Next en VBA**





|Dim intMiContador As Integer<br /><br />**Sub ForNext()<br /><br />**'Seleccionar la primera celda del rango<br />Range("A1").Select<br /><br />For intMiContador = 1 To 10<br /><br />    ActiveCell.Offset(1, 0).Select<br /><br />Next<br /><br />**End Sub**|
|-|





**El For actúa como un Director de Orquesta**

Cuando el código llega a la línea For intMiContador = 1 To 10, sucede lo siguiente:



1. **Asignación Inicial:** El **For** toma la variable **intMiContador** y le mete el primer valor (en este caso, 1).

**2. La Comprobación:** El **For** pregunta: "¿Es 1 menor o igual a 10?". Como la respuesta es sí, deja que se ejecute el código que está adentro (el ActiveCell.Offset...).

**3. El Incremento Automático:** Cuando el código llega a la palabra **Next**, esta le devuelve el control al **For**. En ese microsegundo, el **For** hace: intMiContador = intMiContador + 1.

**4. Repetición:** Ahora la variable vale **2**, y el proceso se repite hasta que llegue a **11**. Cuando llega a 11, el **For** dice: "Ya me pasé del límite (10)", y detiene el bucle.



**¿Y el ActiveCell?**

El **ActiveCell** no tiene **ninguna relación** con el valor de **intMiContador**.

* El **ActiveCell** solo se encarga de lo que pasa **físicamente en la hoja de Excel** (moverse, pintar una celda, leer un valor).
* Podrías quitar la línea del **ActiveCell**, poner un mensaje que diga **"Hola",** y **intMiContador** seguiría contando del 1 al 10 exactamente igual.











































###### **290. Loops - For Next escalonado en VBA**



|Dim intMiContador As Integer<br /><br />**Sub ForNext()<br /><br />**'Seleccionar la primera celda del rango<br />Range("A1").Select<br /><br />For intMiContador = 1 To 10 **Step** 2<br /><br />    ActiveCell.Offset(1, 0).Select<br /><br />Next<br /><br />**End Sub**|
|-|





**Nota:** Ahora solo colocamos el **Step**

































###### **291. Loops - While Wend en VBA**



|Sub LoopWhileWend()<br /><br />'Seleccionar la primera celda del rango<br />Range("A1").Select<br /><br />**While** ActiveCell.Value < 5<br /><br />    ActiveCell.Interior.Color = vbGreen<br />    ActiveCell.Offset(1, 0).Select<br /><br />**Wend<br /><br />**End Sub|
|-|

























###### **292. Pruebas Lógicas - Introducción: Mod\_60\_PruebasLogicas.txt \& Pruebas+Logicas.xlsxm**





**(Solo se dan instrucciones)**















###### **293. Pruebas Lógicas - IF Simple en VBA**

|'Este módulo proporciona los métodos de pruebas lógicas más comunes<br />Dim X As Integer                'Un simple contador usado para los loops (disponible para todas las Subs de este módulo)<br />Dim MiUltimaFila As Integer     'Trae el número de la última fila para el loop For...Next<br /><br /><br />'Prueba lógica usando un If simple<br /><br /><br />**Sub Logica1A()<br />**'Prueba lógica simple usando un If solo y el objeto Range<br />    <br />    'Selecciona la hoja correcta (por el nombre vb)<br />    Hoja1.Select<br />    <br />    'Limpia datos anteriores de columna G<br />    Range("G:G").ClearContents<br />    <br />    'Selecciona el comienzo del rango (la columna B contiene el Género)<br />    Range("B2").Select<br />    <br />    'Mientras que la celda activa no esté vacía...<br />    While ActiveCell.Value <> ""<br />        <br />        'La prueba lógica...<br />        'SI el valor de la celda activa es "Masculino", va a escribir "Es Hombre" en la columna G<br />        If ActiveCell.Value = "Masculino" Then ActiveCell.Offset(0, 5).Value = "Es Hombre"<br />        'Se desplaza una celda hacia abajo<br />        ActiveCell.Offset(1, 0).Select<br />    <br />    'Fin del loop<br />    Wend<br /><br />End Sub<br /><br /><br />**Sub Logica1B()<br /><br />**'\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\* Proyecto de programación<br />'Copiar y pegar Sub Logica1A() aquí, y cambiarlo para que muestre el mensaje si no es Masculino<br />'¡No vale cambiar Masculino a Femenino!<br /><br />End Sub|
|-|





**Resolución**

|Sub Logica1B()<br />'\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\* Proyecto de programación<br /><br />    ' Selecciona la hoja correcta<br />    Hoja1.Select<br />    <br />    ' Limpia datos anteriores de columna G<br />    Range("G:G").ClearContents <br />    <br />    ' Selecciona el comienzo del rango<br />    Range("B2").Select <br />    <br />    ' Mientras que la celda activa no esté vacía...<br />    **While ActiveCell.Value <> "" <br />        <br />        ' Usando el operador "distinto de" (<>)<br />        If ActiveCell.Value <> "Masculino" Then <br />            ' SI NO ES "Masculino", escribe el mensaje de "No es..."<br />            ActiveCell.Offset(0, 5).Value = "No es Masculino"<br />        Else<br />            ' SINO (si sí es Masculino), escribe "Es Hombre"<br />            ActiveCell.Offset(0, 5).Value = "Es Hombre"<br />        End If<br />**        <br />        ' Se desplaza una celda hacia abajo<br />        ActiveCell.Offset(1, 0).Select <br />    <br />    ' Fin del loop<br />    Wend <br /><br />End Sub|
|-|



















































###### **294. Pruebas Lógicas - IF Simple Usando CELLS en VBA**



**Ahora usamos el for para hacerlo mas compacto**

|**Sub Logica1C()<br />**'Prueba lógica simple isando un IF simple y el objeto Cells<br />    <br />     'Selecciona la hoja correcta (por el nombre vb)<br />    Hoja1.Select<br />    <br />    'Limpia datos anteriores de columna G<br />    Range("G:G").ClearContents<br />    <br />    'Selecciona el comienzo del rango (la columna B contiene el Género)<br />    Cells(2, 2).Select<br />    <br />    'Hace un Loop de 50 iteraciones<br />    For X = 1 To 50<br />    <br />        'La prueba lógica...<br />        'SI el valor de la celda (X+1, columna B) is "Masculino", entonces escribe "Es Hombre" en la columna G<br />        If Cells(X + 1, 2) = "Masculino" Then Cells(X + 1, 7).Value = "Es Hombre"<br />        'Observa que no necesitamos hacer offset, ya que el valor de "X" en Cells se incrementa cada vez que pasamos por el loop<br />        <br />    'Fin del loop<br />    Next<br /><br />End Sub|
|-|





































###### **295. Pruebas Logicas - IF / THEN / ELSE en VBA**



|**Sub Logica2A()<br />**'Prueba simple usando If/Then/Else y el objeto Rango<br />    <br />    'Selecciona la hoja correcta (por el nombre vb)<br />    Hoja1.Select<br />    <br />    'Limpia datos anteriores de columna G<br />    Range("G:G").ClearContents<br />    <br />    'Selecciona el comienzo del rango (la columna B contiene el Género)<br />    Range("B2").Select<br />    <br />     'Mientras que la celda activa no esté vacía...<br />     Do While ActiveCell.Value <> ""<br />        <br />        'La prueba lógica...<br />        'SI el valor de la celda activa es "Masculino"...<br />        If ActiveCell.Value = "Masculino" Then<br />            <br />            '...entonces escribe "Es Hombre" en la columna G<br />            ActiveCell.Offset(0, 5).Value = "Es Hombre"<br />            <br />        'Si no...<br />        Else<br />        <br />            '...entonces escribe "Es Mujer" en la columna G<br />            ActiveCell.Offset(0, 5).Value = "Es Mujer"<br />     <br />        'Fin de la prueba lógica<br />        End If<br />    <br />    'Se desplaza una celda hacia abajo<br />    ActiveCell.Offset(1, 0).Select<br />    <br />    'Fin del loop<br />    Loop<br /><br />End Sub<br /><br />**Sub Logica2B()<br /><br />**'\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\* Proyecto de programación<br />'Copiar y pegar Sub Logica2A() aquí, y cambiarlo para ver si la persona es de una edad determinada<br />'Cambia los textos de las respuestas para adaptarlos<br /><br />End Sub|
|-|



|**Sub Logica2B()<br />**'\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\* Proyecto de programación<br /><br />    ' Selecciona la hoja donde están los datos<br />    Hoja1.Select <br />    <br />    ' Limpia los resultados anteriores en la columna G para empezar de cero<br />    Range("G:G").ClearContents <br />    <br />    ' Selecciona la primera celda con edad (Columna D, fila 2)<br />    Range("D2").Select <br />    <br />    ' Mientras que la celda de la edad no esté vacía...<br />    Do While ActiveCell.Value <> "" \[cite: 2]<br />        <br />        ' Si la edad es mayor o igual a 18...<br />        If ActiveCell.Value >= 18 Then \[cite: 3]<br />            <br />            ' Escribe en la columna G (3 columnas a la derecha de D)<br />            ActiveCell.Offset(0, 3).Value = "Es Mayor de Edad"<br />            <br />        Else<br />        <br />            ' Si tiene menos de 18, escribe el mensaje contrario<br />            ActiveCell.Offset(0, 3).Value = "Es Menor de Edad"<br />     <br />        End If<br />    <br />        ' Baja a la siguiente fila para evaluar a la siguiente persona<br />        ActiveCell.Offset(1, 0).Select \[cite: 3]<br />    <br />    Loop \[cite: 3]<br /><br />End Sub|
|-|

























































###### **296. Pruebas Lógicas - IF / THEN / ELSE Usando CELLS en VBA**



|**Sub Logica2C()<br />**'Pruebas Lógicas usando If/Then/Else y el objeto Cells<br />    <br />    'Selecciona la hoja correcta (por el nombre vb)<br />    Hoja1.Select<br />    <br />    'Limpia datos anteriores de columna G<br />    Range("G:G").ClearContents<br />    <br />    'Selecciona el comienzo del rango (la columna B contiene el Género)<br />    Range("B2").Select<br />    <br />    'Obtiene el número de la última fila<br />    MiUltimaFila = Range("B100000").End(xlUp).Row - 1<br />    <br />    'Asigna a X valores desde 1 hasta el de la última fila<br />    For X = 1 To MiUltimaFila<br />        <br />        'La prueba lógica...<br />        'SI el valor de la celda (X+1, columna B) es "Masculino"...<br />        If Cells(X + 1, 2) = "Masculino" Then<br />            '...entonces escribe "Es Hombre" en la columna G<br />            Cells(X + 1, 7).Value = "Es Hombre"<br />        <br />        'Si no...<br />        Else<br />            '...entonces escribe "Es Mujer" en la columna G<br />            Cells(X + 1, 7).Value = "Es Mujer"<br />        <br />        'Fin de la prueba lógica<br />        End If<br />    <br />    'Fin del loop<br />    Next<br /><br />End Sub|
|-|











































###### **297. Pruebas Logicas - IF / THEN / ELSE en VBA con Multiples Criterios**



|<br />**Sub Logica3A()<br />**'Prueba lógica comprobando si 2 criterios son verdaderos<br />    <br />    'Selecciona la hoja correcta (por el nombre vb)<br />    Hoja1.Select<br />    <br />    'Limpia datos anteriores de columna G<br />    Range("G:G").ClearContents<br />    <br />    'Selecciona el comienzo del rango (la columna B contiene el Género)<br />    Range("B2").Select<br />    <br />    'Mientras que la celda activa no esté vacía...<br />    Do While ActiveCell.Value <> ""<br />        <br />        'La prueba lógica...<br />        'SI el valor de la celda activa es "Masculino" Y la columna E = "Marrón"...<br />        If ActiveCell.Value = "Masculino" And ActiveCell.Offset(0, 3).Value = "Marrón" Then<br />            <br />            '...entonces escribe "Es un hombre de pelo marrón" en la columna G<br />            ActiveCell.Offset(0, 5).Value = "Es un hombre de pelo marrón"<br />            'Desplazar una celda hacia abajo<br />            ActiveCell.Offset(1, 0).Select<br />            <br />        'Si no...<br />        Else<br />        <br />            'Desplazar una celda hacia abajo<br />            ActiveCell.Offset(1, 0).Select<br />            <br />        'Fin de la prueba lógica<br />        End If<br />    <br />    'Fin del loop<br />    Loop<br /><br />End Sub<br /><br />**Sub Logica3B()<br /><br />**'\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\* Proyecto de programación<br />'Copiar y pegar Sub Logica3A() aquí, y cambiarlo usando Cells en vez de Range<br />'Observa los ejemplos anteriores y detecta qué elementos cambian<br /><br />End Sub|
|-|

|**Sub Logica3B()<br />**'\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\* Proyecto de programación<br /><br />    ' 1. Selecciona la hoja correcta<br />    Hoja1.Select<br />    <br />    ' 2. Limpia datos anteriores de columna G (Columna 7)<br />    Range("G:G").ClearContents<br />    <br />    ' 3. Obtiene el número de la última fila basándose en la columna B (Género)<br />    ' Usamos el mismo método que en Logica2C<br />    MiUltimaFila = Range("B100000").End(xlUp).Row - 1<br />    <br />    ' 4. Iniciamos el bucle For usando la variable X<br />    For X = 1 To MiUltimaFila<br />        <br />        ' La prueba lógica usando Cells(fila, columna)<br />        ' Cells(X + 1, 2) es Género (Columna B)<br />        ' Cells(X + 1, 5) es Color de Pelo (Columna E)<br />        If Cells(X + 1, 2) = "Masculino" And Cells(X + 1, 5) = "Marrón" Then<br />            <br />            ' Si ambos son verdaderos, escribe en la columna G (Columna 7)<br />            Cells(X + 1, 7).Value = "Es un hombre de pelo marrón"<br />            <br />        End If<br />    <br />    ' Fin del loop (X aumenta automáticamente)<br />    Next<br /><br />End Sub|
|-|











































###### **298. Prueba Logica - Comprobar Un Criterio Verdadero y Uno Falso**



|**Sub Logica3C()<br />**'Prueba lógica comprobando si un criterio es verdadero y otro es falso<br />    <br />    'Selecciona la hoja correcta (por el nombre vb)<br />    Hoja1.Select<br />    <br />    'Limpia datos anteriores de columna G<br />    Range("G:G").ClearContents<br />    <br />    'Selecciona el comienzo del rango (la columna B contiene el Género)<br />    Range("B2").Select<br />    <br />    'Mientras que la celda activa no esté vacía...<br />    **Do While ActiveCell.Value <> ""<br />**        <br />        'La prueba lógica...<br />        'SI el valor de la celda activa es "Masculino" Y la columna E no es igual a "Marrón"...<br />        If ActiveCell.Value = "Masculino" And ActiveCell.Offset(0, 3).Value <> "Marrón" Then<br />            <br />            '...entonces escribe "Es hombre y su pelo NO es marrón" en la columna G<br />            ActiveCell.Offset(0, 5).Value = "Es hombre y su pelo NO es marrón"<br />        <br />        'Fin de la prueba lógica<br />        End If<br />    <br />    'Desplaza una celda hacia abajo<br />    ActiveCell.Offset(1, 0).Select<br />    <br />    'Fin del loop<br />    Loop<br /><br />End Sub<br /><br />**Sub Logica3D()<br /><br />**'\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\* Proyecto de programación<br />'Copiar y pegar Sub Logica3C() aquí, y cambiarlo usando Cells en vez de Range<br />'Observa los ejemplos anteriores y detecta qué elementos cambian<br /><br />End Sub|
|-|





|Sub Logica3D()<br />'\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\* Proyecto de programación<br /><br />    ' Selecciona la hoja correcta<br />    Hoja1.Select<br />    <br />    ' Limpia datos anteriores de columna G<br />    Range("G:G").ClearContents<br />    <br />    ' Obtiene el número de la última fila (usando la variable declarada al inicio)<br />    MiUltimaFila = Range("B100000").End(xlUp).Row - 1<br />    <br />    ' Asigna a X valores desde 1 hasta el de la última fila<br />    **For X = 1 To MiUltimaFila<br />**        <br />        ' La prueba lógica con Cells(fila, columna)<br />        ' Columna 2 es B (Género) y Columna 5 es E (Color de Pelo)<br />        If Cells(X + 1, 2) = "Masculino" And Cells(X + 1, 5) <> "Marrón" Then<br />            <br />            ' Escribe el resultado en la columna 7 (G)<br />            Cells(X + 1, 7).Value = "Es hombre y su pelo NO es marrón"<br />            <br />        End If<br />    <br />    ' Fin del loop (X aumenta automáticamente)<br />    Next<br /><br />End Sub|
|-|











































###### **299. Pruebas Lógicas - Comprobar Si se Cumple Cualquier Criterio**





|**ub Logica3E()<br />**'Pruebalógica comprobando si ALGUNO de los criterios es verdadero<br />    <br />    'Selecciona la hoja correcta (por el nombre vb)<br />    Hoja1.Select<br />    <br />    'Limpia datos anteriores de columna G<br />    Range("G:G").ClearContents<br />    <br />    'Selecciona el comienzo del rango (la columna B contiene el Género)<br />    Range("B2").Select<br />    <br />    'Mientras que la celda activa no esté vacía...<br />    **Do While ActiveCell.Value <> ""<br />**        <br />        'La prueba lógica...<br />        'SI el valor de la celda activa es "Masculino" O si la columna E = "Marrón"...<br />        If ActiveCell.Value = "Masculino" Or ActiveCell.Offset(0, 3).Value = "Marrón" Then<br />            <br />            '...entonces escribe "Esta persona puede ser hombre o tener pelo marrón... o ambas" en la columna G<br />            ActiveCell.Offset(0, 5).Value = "Esta persona puede ser hombre o tener pelo marrón...o ambas"<br /><br />        'Fin de la prueba lógica<br />        End If<br />        <br />        'Desplaza una celda hacia abajo<br />        ActiveCell.Offset(1, 0).Select<br /><br />    'Fin del loop<br />    Loop<br /><br />End Sub<br /><br />**Sub Logica3F()<br /><br />**'\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\* Proyecto de programación<br />'Copiar y pegar Sub Logica3E() aquí, y cambiarlo usando Cells en vez de Range<br />'Observa los ejemplos anteriores y detecta qué elementos cambian<br /><br />End Sub<br />|
|-|

|Sub Logica3F()<br />'\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\* Proyecto de programación<br /><br />    ' Selecciona la hoja correcta<br />    Hoja1.Select<br />    <br />    ' Limpia datos anteriores de columna G<br />    Range("G:G").ClearContents<br />    <br />    ' Obtiene el número de la última fila basándose en la columna B <br />    MiUltimaFila = Range("B100000").End(xlUp).Row - 1 <br />    <br />    ' Inicia el bucle For para recorrer las filas <br />    **For X = 1 To MiUltimaFila<br />**        <br />        ' La prueba lógica usando el operador OR (O inclusivo)<br />        ' Cells(X + 1, 2) es Género (Columna B) \[cite: 2]<br />        ' Cells(X + 1, 5) es Color de Pelo (Columna E) \[cite: 3]<br />        If Cells(X + 1, 2) = "Masculino" Or Cells(X + 1, 5) = "Marrón" Then<br />            <br />            ' Si ALGUNO de los criterios es verdadero, escribe en la columna 7 (G)<br />            Cells(X + 1, 7).Value = "Esta persona puede ser hombre o tener pelo marrón...o ambas"<br />            <br />        End If<br />    <br />    ' El bucle incrementa X automáticamente y pasa a la siguiente fila <br />    Next<br /><br />End Sub|
|-|





































###### **300. Pruebas Logicas - Selección de Casos**



|'Prueba lógica seleccionando el CASO<br /><br /><br />**Sub Logica4A()<br />**'Prueba lógica Seleccionando un CASO y usando el objeto Range<br />    <br />    'Declara una variable local<br />    Dim MiEdad As Integer<br /><br />    'Selecciona la hoja correcta (por el nombre vb)<br />    Hoja1.Select<br />    <br />    'Limpia datos anteriores de columna G<br />    Range("G:G").ClearContents<br />    <br />    'Selecciona el comienzo del rango<br />    Range("A2").Select<br />    <br />    'Obtiene el número de la última fila<br />    MiUltimaFila = Range("B100000").End(xlUp).Row - 1<br />    <br />    'Asigna a X valores desde 1 hasta el de la última fila<br />    For X = 1 To MiUltimaFila<br />        <br />        'Obtener el valor de la columna D (se desplaza 3 columnas desde A)<br />        MiEdad = ActiveCell.Offset(0, 3).Value<br />        <br />        'Comenzar la selección de casos<br />        **Select Case MiEdad<br />**        <br />            Case Is < 20<br />                ActiveCell.Offset(0, 6).Value = "Adolescente"<br />            Case Is < 30<br />                ActiveCell.Offset(0, 6).Value = "Veinteañero"<br />            Case Is < 40<br />                ActiveCell.Offset(0, 6).Value = "Treintañero"<br />            Case Is < 50<br />                ActiveCell.Offset(0, 6).Value = "En los mejores años"<br />            Case Is >= 50<br />                ActiveCell.Offset(0, 6).Value = "Sin comentarios"<br />        <br />        'Finaliza la selección de casos<br />        **End Select<br />**  <br />        'Desplaza una celda hacia abajo<br />        ActiveCell.Offset(1, 0).Select<br />  <br />    'Fin del loop<br />    Next<br /><br />End Sub<br /><br />**Sub Logica4B()<br /><br />**'\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\* Proyecto de programación<br />'Copiar y pegar Sub Logica4A() aquí, y cambiarlo usando Cells en vez de Range<br />'Observa los ejemplos anteriores y detecta qué elementos cambian<br /><br />End Sub<br />|
|-|

|**Sub Logica4B()<br />**'\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\*\* Proyecto de programación<br /><br />    ' Declara una variable local para la edad<br />    Dim MiEdad As Integer<br /><br />    ' Selecciona la hoja correcta<br />    Hoja1.Select<br />    <br />    ' Limpia datos anteriores de columna G (Columna 7)<br />    Range("G:G").ClearContents<br />    <br />    ' Obtiene el número de la última fila basándose en la columna B (Género)<br />    MiUltimaFila = Range("B100000").End(xlUp).Row - 1<br />    <br />    ' Inicia el bucle For para recorrer las filas sin mover el cursor<br />    **For X = 1 To MiUltimaFila<br />**        <br />        ' Obtiene el valor de la columna D (Columna 4) usando coordenadas<br />        ' X + 1 compensa el encabezado<br />        MiEdad = Cells(X + 1, 4).Value<br />        <br />        ' Comenzar la selección de casos basada en la variable MiEdad<br />        **Select Case MiEdad<br />**        <br />            Case Is < 20<br />                ' Escribe en la columna G (Columna 7)<br />                Cells(X + 1, 7).Value = "Adolescente"<br />                <br />            Case Is < 30<br />                Cells(X + 1, 7).Value = "Veinteañero"<br />                <br />            Case Is < 40<br />                Cells(X + 1, 7).Value = "Treintañero"<br />                <br />            Case Is < 50<br />                Cells(X + 1, 7).Value = "En los mejores años"<br />                <br />            Case Is >= 50<br />                Cells(X + 1, 7).Value = "Sin comentarios"<br />        <br />        ' Finaliza la selección de casos<br />        **End Select<br />**  <br />    ' El bucle incrementa X automáticamente y pasa a la siguiente fila<br />    **Next<br /><br />**End Sub|
|-|













