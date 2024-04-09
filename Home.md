# Solución al Examen Parcial del Segundo Corte de Automatización y Control de Procesos
En esta wiki se documentará el proceso de diseño, desarrollo e implementación del sistema requerido de etiquedado.

Para el diseño del sistema de etiquetado, primero se realizó la definición de las variables requeridas para el funcionamiento, incluyendo inputs, outputs, relays internos, tiempos y contadores. A continuacón se presentará la tabla de variables:

<html xmlns:v="urn:schemas-microsoft-com:vml"
xmlns:o="urn:schemas-microsoft-com:office:office"
xmlns:x="urn:schemas-microsoft-com:office:excel"
xmlns="http://www.w3.org/TR/REC-html40">

<head>

<meta name=ProgId content=Excel.Sheet>
<meta name=Generator content="Microsoft Excel 15">
<link id=Main-File rel=Main-File
href="file:///C:/Users/diego/AppData/Local/Temp/msohtmlclip1/01/clip.htm">
<link rel=File-List
href="file:///C:/Users/diego/AppData/Local/Temp/msohtmlclip1/01/clip_filelist.xml">

<!--table
	{mso-displayed-decimal-separator:"\,";
	mso-displayed-thousand-separator:"\.";}
@page
	{margin:0in 0in 0in 0in;
	mso-header-margin:0in;
	mso-footer-margin:0in;}
tr
	{mso-height-source:auto;}
col
	{mso-width-source:auto;}
br
	{mso-data-placement:same-cell;}
td
	{padding-top:1px;
	padding-right:1px;
	padding-left:1px;
	mso-ignore:padding;
	color:black;
	font-size:12.0pt;
	font-weight:400;
	font-style:normal;
	text-decoration:none;
	font-family:Calibri, sans-serif;
	mso-font-charset:0;
	mso-number-format:General;
	text-align:general;
	vertical-align:bottom;
	border:none;
	mso-background-source:auto;
	mso-pattern:auto;
	mso-protection:locked visible;
	white-space:nowrap;
	mso-rotate:0;}
.xl63
	{border:.5pt solid windowtext;}
.xl64
	{color:black;
	border:.5pt solid windowtext;}
.xl65
	{font-weight:700;
	border:.5pt solid windowtext;}
.xl66
	{border-top:none;
	border-right:.5pt solid windowtext;
	border-bottom:none;
	border-left:.5pt solid windowtext;}
-->

</head>

<body link=blue vlink=purple>


Ámbito | Nombre | Tipo de datos | Comentario
-- | -- | -- | --
VAR_GLOBAL | Stop | BOOL | Parado de emergencia
VAR_GLOBAL | Start | BOOL | Inicio del proceso
VAR_GLOBAL | Input0 | BOOL | Sensor de llegada de   caja
VAR_GLOBAL | Input1 | BOOL | Parar cinta
VAR_GLOBAL | Input2 | BOOL | Mover cinta
VAR_GLOBAL | Input3 | BOOL | Pistón girando
VAR_GLOBAL | Input4 | BOOL | Pistón detenido
VAR_GLOBAL | Input5 | BOOL | Caja lista para salir
VAR_GLOBAL | Output0 | BOOL | Motor de la cinta
VAR_GLOBAL | Output1 | BOOL | Motor del pistón
VAR_GLOBAL | DT1 | TON | Tiempo de llegada de caja
VAR_GLOBAL | DT2 | TON | Tiempo de giro pistón
VAR_GLOBAL | DT3 | TON | Tiempo de salida de   caja
VAR_GLOBAL | DT4 | TIME | Tiempo de reiniciar   el sistema
VAR_GLOBAL | ET1 | TIME | Tiempo transcurrido   llegada de caja
VAR_GLOBAL | ET2 | TIME | Tiempo transcurrido   de giro pistón
VAR_GLOBAL | ET3 | TIME | Tiempo transcurrido   de salida caja
VAR_GLOBAL | ET4 | TIME | Tiempo transcurrido   de reinicio sistema
VAR_GLOBAL | IR1 | BOOL | Internal relay para   reinicio del proceso
VAR_GLOBAL | IR2 | BOOL | Internal relay para   tiempo de reinicio
VAR_GLOBAL | IR3 | BOOL | Internal relay para   contar cajas
VAR_GLOBAL | Cinta_on | BOOL | Luz cinta encendida
VAR_GLOBAL | Cinta_off | BOOL | Luz cinta apagada
VAR_GLOBAL | Caja_llega | BOOL | Luz llegada caja
VAR_GLOBAL | Caja_sale | BOOL | Luz caja con etiqueta
VAR_GLOBAL | CilindroB_on | BOOL | Luz motor pistón   encendido
VAR_GLOBAL | CilindroB_off | BOOL | Luz motor pistón   apagado
VAR_GLOBAL | Caja_Entrante | BOOL | Figura imagen de   llegada
VAR_GLOBAL | Caja_Espera | BOOL | Figura imagen en   etiquetadora
VAR_GLOBAL | Caja_Lista | BOOL | Figura imagen con   etiqueta
VAR_GLOBAL | Caja_Saliente | BOOL | Figura imagen   saliendo del sistema
VAR_GLOBAL | Conteo_Cajas | CTU | Contador de cajas
VAR_GLOBAL | Conteo | WORD | Variable de conteo


Ya teniendo claras las variables que se van a utilizar, se realizó el diagrama de secuencia para representar el funcionamiento del sistema y comprender el paso a paso de lo que ingresa y lo que sale. Se puede observar en el siguiente diagrama.

![DiagramaSecuencial drawio (1)](https://github.com/Dikid16/Parcial-2/assets/102059573/b3bb9349-c6df-40a0-8ff4-5255872b9c1b)

Ahora ya teniendo claro el sistema, se aplicó la lógica dentro del programa CODESYS con Ladder de la siguiente forma.

![image](https://github.com/Dikid16/Parcial-2/assets/65243655/a5150a69-d1bf-4a4a-89e5-0a1e1de99108)
![image](https://github.com/Dikid16/Parcial-2/assets/65243655/79534ba3-fc6d-44d2-93ba-54c098060170)
![image](https://github.com/Dikid16/Parcial-2/assets/65243655/53399f5a-1973-41a5-954d-c7f74b3bd3c7)
![image](https://github.com/Dikid16/Parcial-2/assets/65243655/a9c6bdc1-8660-4756-bb23-214d2c6ad3bf)
![image](https://github.com/Dikid16/Parcial-2/assets/65243655/02a1383b-e6c4-4529-8025-1f8f87936019)
![image](https://github.com/Dikid16/Parcial-2/assets/65243655/03fa0d16-908e-4a15-b423-dd734eff2b57)
![image](https://github.com/Dikid16/Parcial-2/assets/65243655/9731770b-3e07-479b-bea6-5178582e62f6)
![image](https://github.com/Dikid16/Parcial-2/assets/65243655/8b01a64d-5fed-49c6-80f5-a1e2ce8f368e)




Por último en esta etapa de diseño, se realizó un diagrama de circuito eléctrico por medio de la herramienta Tinkercad.

![Diseño circuito eléctrico](https://github.com/Dikid16/Parcial-2/assets/102059573/44911d11-c80a-4a68-a96b-783a769e9696)

### Referencias

* 2.4 Physical addressing – autonomy. (s. f.). https://autonomylogic.com/docs/2-4-physical-addressing/

* Muy Fácil De Hacer. (2016, 12 marzo). Proyectos | Cinta Transportadora Casera (muy fácil de hacer) [Vídeo]. YouTube. https://www.youtube.com/watch?v=7UsmJgHU6wk

* Alabajos, I., & Alabajos, I. (2023, 3 abril). Funciones, tipos y características de los pistones del coche. RO-DES Recambios | Tienda online de piezas de desguace. https://www.rodesrecambios.es/blog/motores/elementos-del-motor/pistones-del-vehiculo-funcionamiento-tipos-y-caracteristicas/#:~:text=Funcionamiento%20del%20pist%C3%B3n,-Puede%20que%20creas&text=Cada%20vez%20que%20realizan%20el,el%20pist%C3%B3n%20hacia%20el%20cig%C3%BCe%C3%B1al.

</body>

</html>