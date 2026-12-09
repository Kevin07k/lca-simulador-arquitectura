/* Botones del libro LCA para los 4 videos prácticos (equipo LCA, SIS-131).
   Una sola fuente para las diapositivas (Deck.botones).
   img: captura de la hoja en img/ (w x h en píxeles).
   barra: los botones donde se pulsa. vista: las zonas que hay que señalar mientras se habla.
   r = [x, y, ancho, alto] en píxeles de la captura. hace = qué hace; di = qué decir en el video.
   Las posiciones de los botones salen del propio libro (LCA.xlsm). */
window.BOTONES = {
  par1: {
    hoja: 'Hoja 1 Procesador', img: 'img/G_procesador.png', w: 1151, h: 672,
    barra: [
      { b: 'CARGAR EJEMPLO', r: [13, 72, 136, 28], hace: 'Pone en memoria el programa SUMA (5+4+3+2+1) y deja el PC en 000h.' },
      { b: 'PASO', r: [152, 72, 136, 28], hace: 'Ejecuta una sola instrucción, con animación: FETCH, DECODE, EXECUTE y STORE.' },
      { b: 'EJECUTAR', r: [292, 72, 136, 28], hace: 'Corre el programa hasta HLT, una espera de teclado, un error o Esc.' },
      { b: 'RESET', r: [432, 72, 136, 28], hace: 'Deja la máquina como recién cargada: registros en cero y PC en 000h.' },
      { b: 'DETALLE v', r: [994, 72, 144, 28], hace: 'Baja a los bloques originales de la hoja: la ALU a mano y los programas aritméticos.' }
    ],
    vista: [
      { b: 'Unidad de control', r: [56, 138, 171, 104], hace: 'Muestra la última instrucción decodificada y su efecto.' },
      { b: 'PC e IR', r: [56, 252, 171, 93], hace: 'PC: dirección de la siguiente instrucción. IR: la instrucción en curso.' },
      { b: 'Fases', r: [58, 360, 168, 124], hace: 'Se enciende la fase en curso: FETCH, DECODE, EXECUTE o STORE.' },
      { b: 'Registros AX a DX', r: [241, 140, 246, 244], hace: 'Cada registro en hexadecimal, en decimal y en sus 8 bits.' },
      { b: 'ALU y banderas', r: [505, 138, 152, 176], hace: 'La ALU opera. ZF, CF y SF se encienden según el resultado.' },
      { b: 'Memoria del programa', r: [714, 112, 242, 470], hace: 'El programa en bytes. La fila resaltada es la instrucción a la que apunta el PC.' },
      { b: 'Máquina compartida', r: [12, 631, 1127, 38], hace: 'Resumen de la máquina: las demás hojas muestran los mismos valores.' }
    ]
  },
  par5: {
    hoja: 'Hoja 5 Teclado y LCD', img: 'img/G_teclado_lcd.png', w: 1151, h: 672,
    barra: [
      { b: 'CARGAR ECO', r: [13, 72, 136, 28], hace: 'Pone en memoria el programa ECO: lee una tecla con IN y la muestra con OUT.' },
      { b: 'PASO', r: [152, 72, 136, 28], hace: 'Ejecuta una instrucción: un IN que saca una tecla de la cola, o un OUT que la escribe en la LCD.' },
      { b: 'EJECUTAR', r: [292, 72, 136, 28], hace: 'Corre hasta HLT. Con la cola vacía se queda esperando una tecla, sin error.' },
      { b: 'TECLEAR HOLA', r: [432, 72, 136, 28], hace: 'Mete H, O, L y A en la cola del teclado.' },
      { b: 'TECLEAR PUNTO', r: [571, 72, 136, 28], hace: 'Mete un punto en la cola: es la tecla que termina el programa.' },
      { b: 'RESET', r: [711, 72, 136, 28], hace: 'Vacía la cola y la pantalla y deja la máquina recién cargada.' },
      { b: 'DETALLE v', r: [994, 72, 144, 28], hace: 'Baja a los bloques originales: cola (P13), LCD (P14) y programa ECO (P16).' }
    ],
    vista: [
      { b: 'Cola circular', r: [38, 125, 420, 335], hace: 'Las 8 posiciones E0h–E7h, con los punteros head (lee) y tail (escribe).' },
      { b: 'LCD 8x1', r: [500, 138, 643, 137], hace: 'Ocho caracteres: son los bytes E8h–EFh de la RAM. El cuadro claro es el cursor.' },
      { b: 'Teclado en pantalla', r: [514, 293, 630, 240], hace: 'Un clic en una tecla mete su código ASCII en la cola.' },
      { b: 'Registro AX', r: [25, 508, 214, 82], hace: 'El valor de AX y su carácter ASCII. Un clic abre la CPU.' },
      { b: 'Estado de la CPU', r: [251, 509, 234, 82], hace: 'Dice si la máquina está en HLT, en un error o esperando una tecla (IN).' },
      { b: 'Mensaje de ayuda', r: [12, 598, 1127, 28], hace: 'Una línea que explica qué hace la hoja y qué pulsar.' }
    ]
  },
  par6: {
    hoja: 'Hoja 6 Programas', img: 'img/G_programas.png', w: 1151, h: 672,
    barra: [
      { b: 'NUEVO', r: [13, 72, 136, 28], hace: 'Limpia el editor con un programa de plantilla para empezar uno propio.' },
      { b: 'GUARDAR', r: [152, 72, 136, 28], hace: 'Crea el programa, o actualiza el que está abierto, y lo guarda dentro del libro.' },
      { b: 'BORRAR', r: [292, 72, 136, 28], hace: 'Borra el programa elegido de la lista, después de pedir confirmación.' },
      { b: 'RESTAURAR', r: [432, 72, 136, 28], hace: 'Vuelve a crear los programas de catálogo que se hayan borrado.' },
      { b: 'ENSAMBLAR+CARGAR', r: [571, 72, 136, 28], hace: 'Traduce el texto a bytes y lo carga en la máquina. Si hay un error, indica línea y columna y no carga.' },
      { b: 'PASO', r: [711, 72, 136, 28], hace: 'Ejecuta una instrucción del programa cargado.' },
      { b: 'EJECUTAR', r: [851, 72, 136, 28], hace: 'Corre el programa hasta HLT.' }
    ],
    vista: [
      { b: 'MIS PROGRAMAS', r: [25, 110, 224, 480], hace: 'El directorio: hasta 16 programas. Un clic abre el programa en el editor.' },
      { b: 'NOMBRE', r: [266, 110, 362, 28], hace: 'El nombre con el que se guarda. Si ya existe, GUARDAR lo actualiza.' },
      { b: 'Editor', r: [266, 143, 362, 453], hace: 'El código en ensamblador, una instrucción por línea. Se escribe con un clic dentro.' },
      { b: 'CÓDIGO MÁQUINA', r: [644, 110, 326, 486], hace: 'Los bytes [opcode R X H] de cada instrucción, con su dirección. Aparece al ensamblar.' },
      { b: 'CPU', r: [985, 142, 158, 279], hace: 'PC, registros y LCD de la máquina compartida.' },
      { b: 'Estado', r: [985, 430, 158, 162], hace: 'Dice si la máquina está lista, detenida o con un error.' },
      { b: 'Mensaje de ayuda', r: [12, 598, 1127, 28], hace: 'Explica qué hacer: escribir en el editor y guardar.' }
    ]
  },
  par7: {
    hoja: 'Hoja 7 Kanban y Git', img: 'img/G_kanban.png', w: 1440, h: 840,
    barra: [
      { b: 'SIGUIENTE COMMIT', r: [16, 91, 172, 35], hace: 'Avanza Gitflow un commit: develop, commits en feature, Pull Request, merge y versión 1.0 en main.' },
      { b: 'REINICIAR GIT', r: [193, 91, 172, 35], hace: 'Vuelve el dibujo de ramas al inicio.' },
      { b: 'REINICIAR TABLERO', r: [370, 91, 172, 35], hace: 'Devuelve las ocho tarjetas a Backlog.' }
    ],
    vista: [
      { b: 'Backlog', r: [32, 139, 265, 600], hace: 'Tareas pendientes. Un clic en una tarjeta la pasa a In Progress.' },
      { b: 'In Progress y WIP', r: [307, 139, 265, 600], hace: 'Tareas en curso. El límite WIP es 3: con tres tarjetas, el tablero avisa LIMITE WIP.' },
      { b: 'Tarjeta', r: [316, 181, 244, 60], hace: 'Un clic la mueve: Backlog, In Progress, Done y otra vez Backlog.' },
      { b: 'Done', r: [581, 139, 265, 600], hace: 'Tareas terminadas.' },
      { b: 'Ramas de Gitflow', r: [867, 139, 553, 450], hace: 'Tres carriles: main (versiones), develop (integración) y feature (una tarea).' },
      { b: 'Mensaje del commit', r: [880, 613, 541, 114], hace: 'El tipo y el texto del commit actual (feat, test, docs...).' },
      { b: 'Mensaje de ayuda', r: [16, 748, 1408, 36], hace: 'Recuerda que las tarjetas avanzan solas al usar el ejemplo de otra hoja.' }
    ]
  }
};
