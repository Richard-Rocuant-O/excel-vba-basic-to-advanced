###### **125. Activar Programador**

* Activar opciones de programador -> opciones -> personalizar cinta de opciones



###### **126. Casillas de Verificación**

* Programador -> insertar -> CHECK: casilla control de formulario
* Formato de forma -> alinear horizontalmente
* Formato de forma -> **Distribuir horizontalmente**



Formato de control





=SI(Ingreso!J17=VERDADERO;'Lista de Precios'!C15;0)

=SI(Ingreso!J18=VERDADERO;'Lista de Precios'!C16;0)

=SI(Ingreso!J19=VERDADERO;'Lista de Precios'!C17;0)

=SI(Ingreso!J20=VERDADERO;'Lista de Precios'!C18;0)



###### **127. Botones de Opción**

Programador -> insertar -> Cuadro de grupo (control de formulario)

Programador -> insertar -> Boton de opción (control de formulario)



**Domingo:** =SI(DIASEM(C3)=1;3;J21)

**Salario:** =SI(Ingreso!J22=1;'Lista de Precios'!C21;SI(Ingreso!J22=2;'Lista de Precios'!E21;SI(Ingreso!J22=3;'Lista de Precios'!D21;"")))





###### **128. Cuadros de Texto**

Programador -> insertar -> Cuadro de texto (Control ActiveX)

propiedades: 

linkedcell: para referenciar paginas



###### **129. Concatenar**

**="El día de hoy ha habido ingresos por un total de "\&TEXTO(K9;"$0")\&", y egresos por un total de "\&TEXTO(K14;"$0")\&". Por lo tanto el saldo final del día de la fecha "\&TEXTO(I2;"dd/mm/yyyy")\&" ha sido de "\&TEXTO(K9-K14;"$0")**



Es una fórmula de **concatenación de texto con datos dinámicos.**

Combina texto fijo con valores de celdas usando **\&** y **TEXTO()** para darle formato a los números.



**Estructura:**

|"texto fijo" \& TEXTO(celda; "formato") \& "más texto" \& ...|
|-|



**TEXTO(celda; formato)** convierte un número o fecha en texto con el formato que le indiques:



**"$0" →** formato moneda sin decimales

**"dd/mm/yyyy"** → formato fecha



**Resultado de esa fórmula:**

*"El día de hoy ha habido ingresos por un total de $13.715, y egresos por un total de $630. Por lo tanto el saldo final del día de la fecha 25/06/2020 ha sido de $13.085"*

<b>Regla clave: </b>todo lo que va entre comillas " " es texto fijo, y todo lo que va entre \& son valores dinámicos que se actualizan solos.







