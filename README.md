1.- Descripción del proyecto.

Se trata de una herramienta que automatiza el diseño geométrico de guardas de primer nivel utilizadas en la conservación de archivos históricos. EL programa esta creado en Microsoft Excel mediante Visual Basic for Applications (VBA); permite capturar  las dimensiones de multiples libros en una tabla, posteriormente automáticamente calcular las dimensiones y coordenadas de cada guarda; y  generar un archivo DXF.
![Interfaz de Excel](imagenes/Captura1.PNG)

2.- Problema identificado. 

La fabricación tradicional de guardas requería realizar manualmente la medición, el calculo, trazado y corte de cada pieza.  
La preparación de las guardas necesarias para un archivo completo podría representar meses de trabajo.

3.- Solución desarrollada. 
El programa permite: 
* Registrar las dimensiones de multiples libros
* Configurar parámetros de diseño
* Calcular automaticamente las coordenadas de la guarda
* Incorporar texto en las guardas
* Generar archivos DXF individuales.

4.- Funcionamiento técnico.
El programa se organiza en los siguientes procedimientos:
  General: Cordina el proceso completo
  Recopilar: Recupera los parámetros configurados por el usuario y los almacena en variables
  CalcularCoordenadas: Calcula la geometría de cada guarda
  CalcularCortes: Genera el contorno de la guarda
  CalcularDoblez:  Genera las lineas e doblez
  EscribirTexto: Coloca el texto que sera impreso en cada guarda
  ![Interfaz de Excel](imagenes/Captura2.PNG)
  
5.-Demostración
  https://www.youtube.com/watch?v=4C_v-mlPzn8&t=115s

