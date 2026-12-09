/* Botones del libro LCA para los 4 videos prácticos (equipo LCA, SIS-131).
   Una sola fuente para las diapositivas (Deck.botones) y para guiones.html.
   img: captura de la hoja en img/ (w x h en píxeles).
   barra: los botones donde se pulsa. vista: las zonas que hay que señalar mientras se habla.
   r = [x, y, ancho, alto] en píxeles de la captura. hace = qué hace; di = qué decir en el video.
   Las posiciones de los botones salen del propio libro (LCA.xlsm). */
window.BOTONES = {
  par1: {
    hoja: 'Hoja 1 Procesador', img: 'img/G_procesador.png', w: 1151, h: 672,
    barra: [
      { b: 'CARGAR EJEMPLO', r: [13, 72, 136, 28], hace: 'Pone en memoria el programa SUMA (5+4+3+2+1) y deja el PC en 000h.', di: 'Con Cargar ejemplo ponemos en memoria un programa que suma de cinco a uno. El PC queda en 000h.' },
      { b: 'PASO', r: [152, 72, 136, 28], hace: 'Ejecuta una sola instrucción, con animación: FETCH, DECODE, EXECUTE y STORE.', di: 'Paso ejecuta una instrucción completa y vemos el dato viajar por el bus.' },
      { b: 'EJECUTAR', r: [292, 72, 136, 28], hace: 'Corre el programa hasta HLT, una espera de teclado, un error o Esc.', di: 'Ejecutar corre hasta HLT. Al terminar, AX vale 0Fh, quince.' },
      { b: 'RESET', r: [432, 72, 136, 28], hace: 'Deja la máquina como recién cargada: registros en cero y PC en 000h.', di: 'Reset vuelve todo al inicio para repetir el ejemplo.' },
      { b: 'DETALLE v', r: [994, 72, 144, 28], hace: 'Baja a los bloques originales de la hoja: la ALU a mano y los programas aritméticos.', di: 'Detalle nos lleva a la ALU, para operar a mano, y a los programas aritméticos.' }
    ],
    vista: [
      { b: 'Unidad de control', r: [56, 138, 171, 104], hace: 'Muestra la última instrucción decodificada y su efecto.', di: 'La unidad de control nos dice qué instrucción se ejecutó y su resultado.' },
      { b: 'PC e IR', r: [56, 252, 171, 93], hace: 'PC: dirección de la siguiente instrucción. IR: la instrucción en curso.', di: 'El PC avanza de cuatro en cuatro y el IR recibe cada opcode.' },
      { b: 'Fases', r: [58, 360, 168, 124], hace: 'Se enciende la fase en curso: FETCH, DECODE, EXECUTE o STORE.', di: 'Las cuatro fases se iluminan en orden en cada paso.' },
      { b: 'Registros AX a DX', r: [241, 140, 246, 244], hace: 'Cada registro en hexadecimal, en decimal y en sus 8 bits.', di: 'AX acumula la suma y CX cuenta las vueltas del bucle.' },
      { b: 'ALU y banderas', r: [505, 138, 152, 176], hace: 'La ALU opera. ZF, CF y SF se encienden según el resultado.', di: 'ZF se enciende cuando el resultado es cero, y JNZ decide el salto.' },
      { b: 'Memoria del programa', r: [714, 112, 242, 470], hace: 'El programa en bytes. La fila resaltada es la instrucción a la que apunta el PC.', di: 'La fila resaltada es la instrucción actual, la que marca el PC.' },
      { b: 'Máquina compartida', r: [12, 631, 1127, 38], hace: 'Resumen de la máquina: las demás hojas muestran los mismos valores.', di: 'Todo el libro es una sola computadora: en otra hoja, AX vale lo mismo.' }
    ]
  },
  par5: {
    hoja: 'Hoja 5 Teclado y LCD', img: 'img/G_teclado_lcd.png', w: 1151, h: 672,
    barra: [
      { b: 'CARGAR ECO', r: [13, 72, 136, 28], hace: 'Pone en memoria el programa ECO: lee una tecla con IN y la muestra con OUT.', di: 'Cargar ECO pone en memoria el programa que repite lo que tecleamos.' },
      { b: 'PASO', r: [152, 72, 136, 28], hace: 'Ejecuta una instrucción: un IN que saca una tecla de la cola, o un OUT que la escribe en la LCD.', di: 'Paso a paso vemos cómo IN saca la H de la cola y OUT la escribe en pantalla.' },
      { b: 'EJECUTAR', r: [292, 72, 136, 28], hace: 'Corre hasta HLT. Con la cola vacía se queda esperando una tecla, sin error.', di: 'Ejecutar muestra todo lo tecleado y vuelve a esperar cuando la cola se vacía.' },
      { b: 'TECLEAR HOLA', r: [432, 72, 136, 28], hace: 'Mete H, O, L y A en la cola del teclado.', di: 'Tecleamos HOLA: entran cuatro códigos ASCII en la cola.' },
      { b: 'TECLEAR PUNTO', r: [571, 72, 136, 28], hace: 'Mete un punto en la cola: es la tecla que termina el programa.', di: 'El punto le dice a ECO que termine con HLT.' },
      { b: 'RESET', r: [711, 72, 136, 28], hace: 'Vacía la cola y la pantalla y deja la máquina recién cargada.', di: 'Reset deja la cola vacía y la LCD en blanco.' },
      { b: 'DETALLE v', r: [994, 72, 144, 28], hace: 'Baja a los bloques originales: cola (P13), LCD (P14) y programa ECO (P16).', di: 'Detalle nos lleva a la cola, a la LCD y al ECO con sus propios botones.' }
    ],
    vista: [
      { b: 'Cola circular', r: [38, 125, 420, 335], hace: 'Las 8 posiciones E0h–E7h, con los punteros head (lee) y tail (escribe).', di: 'La cola es FIFO: tail marca dónde se escribe y head dónde se lee.' },
      { b: 'LCD 8x1', r: [500, 138, 643, 137], hace: 'Ocho caracteres: son los bytes E8h–EFh de la RAM. El cuadro claro es el cursor.', di: 'La pantalla muestra exactamente los bytes de E8h a EFh.' },
      { b: 'Teclado en pantalla', r: [514, 293, 630, 240], hace: 'Un clic en una tecla mete su código ASCII en la cola.', di: 'También podemos pulsar teclas sueltas con el ratón.' },
      { b: 'Registro AX', r: [25, 508, 214, 82], hace: 'El valor de AX y su carácter ASCII. Un clic abre la CPU.', di: 'IN deja la tecla en AX y OUT la envía de AX a la pantalla.' },
      { b: 'Estado de la CPU', r: [251, 509, 234, 82], hace: 'Dice si la máquina está en HLT, en un error o esperando una tecla (IN).', di: 'Con la cola vacía se lee ESPERANDO TECLA: no es un error.' },
      { b: 'Mensaje de ayuda', r: [12, 598, 1127, 28], hace: 'Una línea que explica qué hace la hoja y qué pulsar.', di: 'Esta línea nos recuerda: las teclas entran a la cola y Ejecutar las pasa al LCD.' }
    ]
  },
  par6: {
    hoja: 'Hoja 6 Programas', img: 'img/G_programas.png', w: 1151, h: 672,
    barra: [
      { b: 'NUEVO', r: [13, 72, 136, 28], hace: 'Limpia el editor con un programa de plantilla para empezar uno propio.', di: 'Nuevo limpia el editor. Le damos un nombre y escribimos el código.' },
      { b: 'GUARDAR', r: [152, 72, 136, 28], hace: 'Crea el programa, o actualiza el que está abierto, y lo guarda dentro del libro.', di: 'Guardar lo deja en el directorio, dentro del libro, aunque cerremos Excel.' },
      { b: 'BORRAR', r: [292, 72, 136, 28], hace: 'Borra el programa elegido de la lista, después de pedir confirmación.', di: 'Borrar pide confirmación y el programa desaparece del directorio.' },
      { b: 'RESTAURAR', r: [432, 72, 136, 28], hace: 'Vuelve a crear los programas de catálogo que se hayan borrado.', di: 'Restaurar recupera los programas de ejemplo que se borren.' },
      { b: 'ENSAMBLAR+CARGAR', r: [571, 72, 136, 28], hace: 'Traduce el texto a bytes y lo carga en la máquina. Si hay un error, indica línea y columna y no carga.', di: 'Ensamblar y cargar convierte el texto en bytes. Si hay un error, no cambia la máquina.' },
      { b: 'PASO', r: [711, 72, 136, 28], hace: 'Ejecuta una instrucción del programa cargado.', di: 'Paso ejecuta una instrucción y la CPU de la derecha se actualiza.' },
      { b: 'EJECUTAR', r: [851, 72, 136, 28], hace: 'Corre el programa hasta HLT.', di: 'Ejecutar corre el programa; al final AX vale 0Dh, trece.' }
    ],
    vista: [
      { b: 'MIS PROGRAMAS', r: [25, 110, 224, 480], hace: 'El directorio: hasta 16 programas. Un clic abre el programa en el editor.', di: 'Un clic en la lista abre el programa en el editor: esa es la lectura.' },
      { b: 'NOMBRE', r: [266, 110, 362, 28], hace: 'El nombre con el que se guarda. Si ya existe, GUARDAR lo actualiza.', di: 'El nombre identifica al programa; si ya existe, se actualiza sin duplicarlo.' },
      { b: 'Editor', r: [266, 143, 362, 453], hace: 'El código en ensamblador, una instrucción por línea. Se escribe con un clic dentro.', di: 'Aquí escribimos el programa, una instrucción por línea.' },
      { b: 'CÓDIGO MÁQUINA', r: [644, 110, 326, 486], hace: 'Los bytes [opcode R X H] de cada instrucción, con su dirección. Aparece al ensamblar.', di: 'Cada instrucción son cuatro bytes: por ejemplo, JNZ es 32, 00, 08, 00.' },
      { b: 'CPU', r: [985, 142, 158, 279], hace: 'PC, registros y LCD de la máquina compartida.', di: 'La CPU muestra el resultado: AX vale 0Dh al terminar.' },
      { b: 'Estado', r: [985, 430, 158, 162], hace: 'Dice si la máquina está lista, detenida o con un error.', di: 'Aquí leemos LISTO, DETENIDO o el aviso del ensamblador.' },
      { b: 'Mensaje de ayuda', r: [12, 598, 1127, 28], hace: 'Explica qué hacer: escribir en el editor y guardar.', di: 'Esta línea recuerda: GUARDAR crea o actualiza, y los programas quedan en el libro.' }
    ]
  },
  par7: {
    hoja: 'Hoja 7 Kanban y Git', img: 'img/G_kanban.png', w: 1440, h: 840,
    barra: [
      { b: 'SIGUIENTE COMMIT', r: [16, 91, 172, 35], hace: 'Avanza Gitflow un commit: develop, commits en feature, Pull Request, merge y versión 1.0 en main.', di: 'Cada clic es un commit: vemos el orden desde develop hasta la versión 1.0 en main.' },
      { b: 'REINICIAR GIT', r: [193, 91, 172, 35], hace: 'Vuelve el dibujo de ramas al inicio.', di: 'Reiniciar Git deja el árbol de ramas en el punto de partida.' },
      { b: 'REINICIAR TABLERO', r: [370, 91, 172, 35], hace: 'Devuelve las ocho tarjetas a Backlog.', di: 'Reiniciar tablero devuelve todas las tarjetas a Backlog.' }
    ],
    vista: [
      { b: 'Backlog', r: [32, 139, 265, 600], hace: 'Tareas pendientes. Un clic en una tarjeta la pasa a In Progress.', di: 'Backlog guarda las tareas pendientes: un clic en una tarjeta la empieza.' },
      { b: 'In Progress y WIP', r: [307, 139, 265, 600], hace: 'Tareas en curso. El límite WIP es 3: con tres tarjetas, el tablero avisa LIMITE WIP.', di: 'El límite WIP es tres: primero se termina una tarea, después se empieza otra.' },
      { b: 'Tarjeta', r: [316, 181, 244, 60], hace: 'Un clic la mueve: Backlog, In Progress, Done y otra vez Backlog.', di: 'Cada tarjeta es un video del proyecto, y se mueve con un clic.' },
      { b: 'Done', r: [581, 139, 265, 600], hace: 'Tareas terminadas.', di: 'Done reúne lo terminado: el flujo avanza de izquierda a derecha.' },
      { b: 'Ramas de Gitflow', r: [867, 139, 553, 450], hace: 'Tres carriles: main (versiones), develop (integración) y feature (una tarea).', di: 'Main es lo estable, develop integra y cada tarea tiene su rama feature.' },
      { b: 'Mensaje del commit', r: [880, 613, 541, 114], hace: 'El tipo y el texto del commit actual (feat, test, docs...).', di: 'Cada commit lleva un prefijo que dice qué tipo de cambio es.' },
      { b: 'Mensaje de ayuda', r: [16, 748, 1408, 36], hace: 'Recuerda que las tarjetas avanzan solas al usar el ejemplo de otra hoja.', di: 'Las tarjetas también avanzan solas al usar las otras hojas del simulador.' }
    ]
  }
};
