/* Guiones de voz en off (equipo LCA, SIS-131).
   Dos videos por par (teoría y práctica, grabados por separado): 8 videos en total para los pares 1, 5, 6 y 7, cada uno de 5 minutos como máximo.
   teoria (parte 1): un texto por capítulo de la diapositiva 3D (parN-dron.html), en el mismo orden.
   practica (parte 2): escenas en el libro Excel LCA (a = lo que se hace en pantalla, v = lo que se dice).
   Tecla G en cualquier diapositiva: abre el teleprompter en otra ventana; sigue al capítulo actual
   y las flechas también funcionan desde esa ventana. guiones.html muestra todo para imprimir. */
window.GUIONES = {
  par1: {
    titulo: 'Par 1 · Von Neumann, registros y ciclo de instrucción',
    teoria: [
      { t: 'El modelo de Von Neumann', v: 'Hola, somos el equipo LCA. Veremos cómo funciona una computadora por dentro y cómo ejecuta cada instrucción.' },
      { t: 'Programa almacenado', v: 'La idea de Von Neumann es el programa almacenado: instrucciones y datos viven juntos en la misma memoria.' },
      { t: 'El procesador por fuera', v: 'Por fuera, el procesador es un chip cuyas patas llevan direcciones, datos y control.' },
      { t: 'Capa por capa', v: 'Por dentro hay silicio con millones de transistores organizados en bloques.' },
      { t: 'Una ciudad de circuitos', v: 'Parece una ciudad: registros, buses y la ALU. Nuestra máquina LCA es de ocho bits.' },
      { t: 'Unidad de control', v: 'La unidad de control dirige: decodifica la instrucción y activa las señales en orden, con una micro-palabra de veinticinco señales.' },
      { t: 'Registros AX, BX, CX y DX', v: 'AX, BX, CX y DX son los registros generales de ocho bits, la memoria más rápida.' },
      { t: 'ALU y banderas', v: 'La ALU calcula y actualiza tres banderas: cero, acarreo y signo. Los saltos las leen.' },
      { t: 'PC, IR, MAR y MDR', v: 'El PC apunta a la siguiente instrucción, el IR guarda la actual, y MAR y MDR llevan la dirección y el dato.' },
      { t: 'El reloj', v: 'El reloj marca el ritmo: en cada pulso se da un paso.' },
      { t: 'Los tres buses', v: 'Hay buses de direcciones, datos y control. Solo un dispositivo escribe a la vez; los demás quedan en alta impedancia.' },
      { t: 'FETCH', v: 'En FETCH, el PC pasa al MAR y la instrucción de cuatro bytes llega al IR.' },
      { t: 'DECODE', v: 'En DECODE, la unidad de control entiende qué instrucción es y qué registros usa.' },
      { t: 'EXECUTE', v: 'En EXECUTE, la ALU opera o se decide un salto.' },
      { t: 'STORE', v: 'En STORE se guarda el resultado. Con ADD AX, CX, cinco queda en AX y el PC pasa a 00Ch.' },
      { t: 'Cuello de botella', v: 'Compartir un solo camino a la memoria es el cuello de botella de Von Neumann; por eso existen las cachés.' },
      { t: 'Todo el recorrido', v: 'Buscar, decodificar, ejecutar y guardar. En el siguiente video lo vemos en nuestro simulador.' }
    ],
    practica: [
      { t: 'Cambiar a Excel', a: 'Abrir el libro LCA (ya con contenido habilitado).', v: 'Hola, somos el equipo LCA. En este video práctico usamos nuestro simulador, hecho en Excel con VBA.' },
      { t: 'La hoja del procesador', a: 'Hoja 1 Procesador. Señalar los bloques.', v: 'En la hoja uno vemos la unidad de control, los registros en bits, la ALU, las banderas y la memoria.' },
      { t: 'Cargar el ejemplo', a: 'CARGAR EJEMPLO.', v: 'Cargamos un programa que suma de cinco a uno. El PC está en 000h.' },
      { t: 'Primer paso', a: 'PASO (1.ª vez): MOV AX, #00h.', v: 'Primer paso: AX queda en cero.' },
      { t: 'Segundo paso', a: 'PASO (2.ª vez): MOV CX, #05h.', v: 'Segundo paso: CX vale cinco, el contador.' },
      { t: 'La suma', a: 'PASO en ADD AX, CX. Señalar IR, ALU y AX.', v: 'En la suma se ven las cuatro fases: la instrucción llega al IR, la ALU suma y AX recibe cinco.' },
      { t: 'DEC CX', a: 'PASO (en DEC CX). Señalar ZF.', v: 'CX baja a cuatro.' },
      { t: 'JNZ', a: 'PASO (en JNZ).', v: 'Como no es cero, JNZ salta atrás.' },
      { t: 'Hasta el final', a: 'EJECUTAR hasta HLT.', v: 'Al terminar, AX vale 0Fh, quince, y ZF quedó en uno.' },
      { t: 'Una sola máquina', a: 'Señalar la franja verde de abajo.', v: 'La franja verde muestra la máquina que comparten todas las hojas.' },
      { t: 'La traza', a: 'Abrir la hoja Logs.', v: 'En Logs queda la traza de cada instrucción.' },
      { t: 'Cierre', a: 'Diapositiva final.', v: 'Ese es el ciclo de instrucción funcionando. Gracias.' }
    ]
  },
  par5: {
    titulo: 'Par 5 · Entrada y salida: teclado, cola y LCD',
    teoria: [
      { t: 'Del teclado a la pantalla', v: 'Hola, somos el equipo LCA. Seguiremos el viaje de una tecla hasta la pantalla.' },
      { t: 'La CPU solo sabe leer y escribir bytes', v: 'La CPU no sabe qué es un teclado: solo lee y escribe bytes en direcciones. Por eso el dispositivo debe parecer memoria.' },
      { t: 'E/S mapeada en memoria', v: 'Eso es la entrada y salida mapeada en memoria. En LCA, el marco siete está reservado y las instrucciones IN y OUT activan la señal IO.' },
      { t: 'Dos zonas de 8 bytes', v: 'De E0h a E7h está la cola del teclado, y de E8h a EFh la memoria de video de la LCD.' },
      { t: 'Se pulsa una tecla', v: 'Al pulsar una tecla se guarda su código ASCII; la H es 48h. La CPU todavía no hizo nada.' },
      { t: 'Cola circular de 8 bytes', v: 'La cola es circular y FIFO: lo primero que entra es lo primero que sale. Tail marca dónde escribir y head dónde leer. Una novena tecla se rechaza.' },
      { t: '¿Y si no hay teclas?', v: 'Si la cola está vacía, la CPU no da error: espera sin avanzar el PC.' },
      { t: 'IN AX', v: 'IN AX pone la tecla más antigua en el bus, la carga en AX y avanza head.' },
      { t: 'OUT AX', v: 'OUT AX pone AX en el bus, lo guarda en la celda del cursor y avanza el cursor.' },
      { t: 'LCD 8x1', v: 'La pantalla tiene ocho caracteres; el noveno vuelve al inicio y pisa el primero.' },
      { t: 'El programa ECO', v: 'El programa ECO repite: leer con IN, mostrar con OUT, y termina al recibir un punto.' },
      { t: 'Entrada y salida en cuatro ideas', v: 'Dispositivos como memoria, cola FIFO, espera sin error y video en RAM. En el siguiente video lo vemos en el simulador.' }
    ],
    practica: [
      { t: 'Cambiar a Excel', a: 'Abrir el libro LCA.', v: 'Hola, somos el equipo LCA. En este video práctico veremos el programa ECO en nuestro simulador.' },
      { t: 'La hoja de teclado y LCD', a: 'Hoja 5 Teclado y LCD. Señalar cola y pantalla.', v: 'Arriba está la cola circular con head y tail; abajo, el teclado y la LCD.' },
      { t: 'Cargar el programa', a: 'CARGAR ECO.', v: 'Cargar ECO pone el programa en memoria.' },
      { t: 'La CPU espera', a: 'EJECUTAR con la cola vacía.', v: 'Con la cola vacía la máquina queda esperando; el PC se queda en IN.' },
      { t: 'Teclear HOLA', a: 'TECLEAR HOLA. Señalar 48 4F 4C 41 y el tail.', v: 'Tecleamos HOLA: entran cuatro códigos ASCII y tail avanza.' },
      { t: 'Primer paso', a: 'PASO (1.ª vez): MOV BX, #2Eh.', v: 'BX recibe el punto, la tecla de fin.' },
      { t: 'Segundo paso', a: 'PASO (2.ª vez): MOV CX, #00h.', v: 'CX contará los caracteres.' },
      { t: 'IN AX', a: 'PASO (3.ª vez): IN AX. Señalar la cola y AX.', v: 'IN saca la H de la cola y la deja en AX.' },
      { t: 'CMP AX, BX', a: 'PASO (4.ª vez): CMP AX, BX.', v: 'Compara con el punto: no es igual.' },
      { t: 'JZ', a: 'PASO (5.ª vez): JZ.', v: 'No salta, porque no es el fin.' },
      { t: 'OUT AX', a: 'PASO (6.ª vez): OUT AX. Señalar la LCD.', v: 'OUT escribe la H en la primera celda.' },
      { t: 'Ejecutar', a: 'EJECUTAR.', v: 'Al ejecutar aparece HOLA y vuelve a esperar.' },
      { t: 'Fin con punto', a: 'TECLEAR PUNTO y EJECUTAR.', v: 'Con un punto, el programa se detiene en HLT.' },
      { t: 'Cola llena', a: 'DETALLE v, bloque P13: LLENAR (9).', v: 'Si metemos nueve teclas, entran ocho y la novena activa KBD_FULL.' },
      { t: 'Cierre', a: 'Diapositiva final.', v: 'La tecla esperó en RAM hasta que la CPU la leyó. Gracias.' }
    ]
  },
  par6: {
    titulo: 'Par 6 · ISA, ensamblador y programas',
    teoria: [
      { t: 'Del mnemónico al código máquina', v: 'Hola, somos el equipo LCA. ¿Cómo entiende una CPU algo como ADD AX, CX?' },
      { t: '¿Qué es una ISA?', v: 'La ISA es el contrato entre software y hardware: qué instrucciones existen y cómo se escriben en bytes.' },
      { t: 'Cuatro bytes: opcode, R, X, H', v: 'En LCA cada instrucción mide cuatro bytes: opcode, R, X y H. MOV CX, #05h es 10, 02, 05, 00.' },
      { t: 'Las familias de instrucciones', v: 'Hay instrucciones de datos, aritméticas, saltos y de entrada y salida.' },
      { t: 'Una dirección en dos bytes', v: 'Las direcciones de nueve bits se reparten en H y X: 01h y 00h forman 100h.' },
      { t: 'El programa es texto', v: 'Un programa empieza como texto, con etiquetas que dan nombre a direcciones.' },
      { t: 'Primera pasada', v: 'En la primera pasada, el ensamblador anota la dirección de cada etiqueta.' },
      { t: 'Segunda pasada', v: 'En la segunda traduce cada mnemónico a sus bytes.' },
      { t: 'Errores antes de ejecutar', v: 'Si hay un error, indica línea y columna, y la máquina no cambia.' },
      { t: 'El cargador', v: 'El cargador copia el programa a las páginas virtuales y reinicia la CPU con el PC en cero.' },
      { t: 'La CPU lee los bytes', v: 'La CPU busca cada instrucción y el PC avanza de cuatro en cuatro hasta HLT.' },
      { t: 'El directorio', v: 'LCA trae un catálogo de nueve programas de ejemplo.' },
      { t: 'Las operaciones CRUD', v: 'El gestor permite crear, leer, actualizar y borrar programas.' },
      { t: 'El viaje de un programa', v: 'Texto, ensamblador, cargador y CPU. En el siguiente video lo hacemos en el simulador.' }
    ],
    practica: [
      { t: 'Cambiar a Excel', a: 'Abrir el libro LCA.', v: 'Hola, somos el equipo LCA. En este video práctico escribimos y ejecutamos programas.' },
      { t: 'La hoja de programas', a: 'Hoja 6 Programas.', v: 'A la izquierda el directorio, en el centro el editor y a la derecha el código máquina.' },
      { t: 'Abrir un ejemplo', a: 'Clic en EJEMPLO SUMA (P12), en MIS PROGRAMAS → ENSAMBLAR+CARGAR. Señalar la fila 010h.', v: 'Abrimos un ejemplo del directorio y lo ensamblamos; JNZ es 32, 00, 08, 00.' },
      { t: 'Crear un programa', a: 'NUEVO. Nombre: SUMA67. Código: MOV AX, #06h / MOV BX, #07h / ADD AX, BX / ST [101h], AX / HLT.', v: 'Creamos uno propio que suma seis más siete y guarda el resultado.' },
      { t: 'Guardar', a: 'GUARDAR.', v: 'Al guardar, queda en el directorio, dentro del libro.' },
      { t: 'Un error a propósito', a: 'Cambiar BX por EX en ADD → ENSAMBLAR+CARGAR.', v: 'EX no existe: el ensamblador señala la línea y la columna.' },
      { t: 'Corregir y cargar', a: 'Volver a BX → ENSAMBLAR+CARGAR.', v: 'Corregimos el registro y volvemos a ensamblar.' },
      { t: 'Primer paso', a: 'PASO (1.ª vez): MOV AX, #06h.', v: 'AX recibe seis.' },
      { t: 'Segundo paso', a: 'PASO (2.ª vez): MOV BX, #07h.', v: 'BX recibe siete.' },
      { t: 'Tercer paso', a: 'PASO (3.ª vez): ADD AX, BX.', v: 'La suma deja trece en AX.' },
      { t: 'Ejecutar', a: 'EJECUTAR hasta HLT. Señalar AX = 0Dh en la CPU.', v: 'Al ejecutar, AX vale 0Dh, trece.' },
      { t: 'Editar y leer', a: 'Cambiar #07h por #09h → GUARDAR. Clic en el programa.', v: 'Editamos y guardamos sin duplicar; con un clic lo volvemos a leer.' },
      { t: 'Borrar', a: 'BORRAR → Sí.', v: 'Borrar pide confirmación. Así completamos el CRUD.' },
      { t: 'Catálogo', a: 'Clic en ECO TECLADO-LCD (P16). Si se borró algún programa del catálogo, RESTAURAR.', v: 'El directorio trae los nueve programas de ejemplo; RESTAURAR recupera los que se borren.' },
      { t: 'Cierre', a: 'Diapositiva final.', v: 'De texto a bytes y de bytes a ejecución. Gracias.' }
    ]
  },
  par7: {
    titulo: 'Par 7 · Kanban y Gitflow',
    teoria: [
      { t: 'Kanban y Gitflow', v: 'Hola, somos el equipo LCA. Mostraremos cómo organizamos el trabajo y el código.' },
      { t: 'Dos personas, un mismo proyecto', v: 'Siendo dos, había que saber quién hace qué y no pisarnos. Kanban ordena las tareas y Gitflow el código.' },
      { t: 'Visualizar el trabajo', v: 'En Kanban cada tarea es una tarjeta con responsable, y las columnas son Backlog, In Progress y Done.' },
      { t: 'Flujo continuo', v: 'No hay bloques de tiempo: al liberar espacio se toma la siguiente tarjeta.' },
      { t: 'Límite de trabajo en curso (WIP)', v: 'El límite WIP fija el máximo de tareas en progreso: primero se termina, después se empieza.' },
      { t: 'Lead time y cycle time', v: 'El lead time va del pedido a la entrega; el cycle time, del inicio al fin.' },
      { t: 'Tres niveles de ramas', v: 'Gitflow usa main para versiones estables, develop para integrar y una rama feature por tarea.' },
      { t: 'Cada uno en su rama', v: 'Cada rama lleva el nombre de la persona y de la tarea.' },
      { t: 'Commits semánticos', v: 'Los commits usan prefijos: feat, test, docs y fix.' },
      { t: 'Pull Request y code review', v: 'Al terminar se abre un Pull Request y el compañero lo revisa.' },
      { t: 'Merge a develop', v: 'Aprobado, se integra con un merge commit que conserva la autoría.' },
      { t: 'Versión 1.0 en main', v: 'Con todo verificado, develop pasa a main: la versión 1.0.' },
      { t: 'Una tarjeta, una rama, un PR', v: 'El ciclo es una tarjeta, una rama y un Pull Request.' },
      { t: 'Orden en el trabajo y en el código', v: 'En el siguiente video lo vemos en el simulador y en nuestro repositorio.' }
    ],
    practica: [
      { t: 'Preparación', a: 'Tener abiertos el libro LCA, el tablero, un PR cerrado y la terminal.', v: 'Hola, somos el equipo LCA. En este video práctico vemos Kanban y Gitflow en acción.' },
      { t: 'El tablero en el simulador', a: 'Hoja 7 Kanban y Git → REINICIAR TABLERO. Señalar las tres columnas y las ocho tarjetas.', v: 'Cada tarjeta es un video del proyecto y todas empiezan en Backlog. El límite WIP es de tres.' },
      { t: 'El límite WIP', a: 'Clic en tres tarjetas de Backlog y luego en una cuarta. Señalar el aviso LIMITE WIP.', v: 'Pasamos tres tarjetas a In Progress. Si empezamos una cuarta, el tablero lo impide.' },
      { t: 'Flujo continuo', a: 'Clic en una tarjeta de In Progress (pasa a Done) y de nuevo en la cuarta de Backlog.', v: 'Al terminar una, entra la siguiente.' },
      { t: 'Git: main', a: 'REINICIAR GIT y SIGUIENTE COMMIT (1.ª vez).', v: 'Main: la versión estable inicial.' },
      { t: 'Git: develop', a: 'SIGUIENTE COMMIT (2.ª vez).', v: 'Develop: la rama de integración.' },
      { t: 'Git: feat', a: 'SIGUIENTE COMMIT (3.ª vez).', v: 'En la rama feature, un commit feat.' },
      { t: 'Git: test', a: 'SIGUIENTE COMMIT (4.ª vez).', v: 'Otro commit, de tipo test.' },
      { t: 'Git: docs', a: 'SIGUIENTE COMMIT (5.ª vez).', v: 'Y otro, de tipo docs.' },
      { t: 'Git: Pull Request', a: 'SIGUIENTE COMMIT (6.ª vez).', v: 'El compañero revisa el Pull Request.' },
      { t: 'Git: merge', a: 'SIGUIENTE COMMIT (7.ª vez).', v: 'Merge commit a develop.' },
      { t: 'Git: versión 1.0', a: 'SIGUIENTE COMMIT (8.ª vez).', v: 'Develop pasa a main: versión 1.0.' },
      { t: 'El tablero real', a: 'GitHub Projects del equipo. Abrir una tarea.', v: 'Este es nuestro tablero real, con responsable y criterios en cada tarea.' },
      { t: 'Un Pull Request', a: 'Abrir el PR cerrado: Commits y Files changed.', v: 'En este Pull Request se ven la rama, los commits, los cambios y el merge.' },
      { t: 'Ramas e historial', a: 'git branch -a · git log --graph --oneline --all -25 · git shortlog -sn --all', v: 'En la terminal vemos las ramas, el árbol de merges y los commits de cada uno.' },
      { t: 'Cierre', a: 'Diapositiva del flujo en 3D.', v: 'El tablero muestra el trabajo y Git guarda la historia. Gracias.' }
    ]
  }
};

/* Teleprompter: G abre (o trae al frente) una ventana con el guion, como texto corrido.
   Teoría: sigue al capítulo de la diapositiva. Práctica: ↓ / → avanzan, ↑ / ← retroceden, o clic en una línea.
   + / − cambian el tamaño de la letra. La ventana es aparte: en OBS captura solo la ventana de la diapositiva o de Excel. */
(function () {
  const m = location.pathname.match(/par(\d)(-dron)?\.html$/i);
  if (!m) return;
  const g = window.GUIONES['par' + m[1]];
  if (!g) return;
  const mode = m[2] ? 'teoria' : 'practica';
  const items = g[mode];
  let idx = 0, size = 34, win = null, box = null;
  const css = `html,body{margin:0;height:100%;background:#0b1120;color:#e2e8f0;font-family:'Segoe UI',system-ui,sans-serif}
    #pt-bar{position:fixed;top:0;left:0;right:0;z-index:3;padding:8px 18px;background:#0b1120ee;color:#64748b;font-size:13px;letter-spacing:.04em;display:flex;justify-content:space-between;border-bottom:1px solid #1e293b}
    #pt-scroll{position:absolute;top:34px;bottom:0;left:0;right:0;overflow-y:auto;scroll-behavior:smooth;padding:34vh 6% 40vh;-webkit-mask-image:linear-gradient(transparent 0,#000 18%,#000 82%,transparent 100%);mask-image:linear-gradient(transparent 0,#000 18%,#000 82%,transparent 100%)}
    #pt-scroll::-webkit-scrollbar{display:none}
    .pt-l{margin:0 0 .9em;line-height:1.5;opacity:.28;transition:opacity .6s ease,transform .6s ease;transform-origin:left center;cursor:pointer}
    .pt-l.past{opacity:.22}.pt-l.next{opacity:.5}.pt-l.cur{opacity:1;transform:scale(1.03)}
    .pt-t{font-size:.4em;color:#7dd3fc;letter-spacing:.08em;text-transform:uppercase;margin-bottom:.2em}
    .pt-a{font-size:.5em;color:#facc15;margin-bottom:.25em}`;
  function build(root) {
    root.innerHTML = `<div id="pt-bar"><span>${g.titulo} · ${mode === 'teoria' ? 'TEORÍA' : 'PRÁCTICA'}</span><span>${mode === 'teoria' ? '← → siguen la diapositiva' : '↓ ↑ para avanzar'} · + − tamaño</span></div>
      <div id="pt-scroll">${items.map((c, i) => `<div class="pt-l" data-i="${i}"><div class="pt-t">${c.t}</div>${c.a ? `<div class="pt-a">▶ ${c.a}</div>` : ''}${c.v}</div>`).join('')}</div>`;
    root.querySelectorAll('.pt-l').forEach(p => p.addEventListener('click', () => { if (mode === 'practica') { idx = +p.dataset.i; render(); } }));
  }
  function paint(root) {
    const sc = root.querySelector('#pt-scroll'); if (!sc) return;
    sc.style.fontSize = size + 'px';
    const ls = sc.querySelectorAll('.pt-l');
    ls.forEach((p, i) => { p.className = 'pt-l' + (i < idx ? ' past' : i === idx ? ' cur' : i === idx + 1 ? ' next' : ''); });
    const cur = ls[idx];
    if (cur) sc.scrollTo({ top: cur.offsetTop - sc.clientHeight * 0.34, behavior: 'smooth' });
  }
  function render() {
    if (win && !win.closed) paint(win.document);
    if (box) paint(box);
  }
  function step(d) { idx = Math.max(0, Math.min(items.length - 1, idx + d)); render(); }
  function inPage() {
    if (box) { box.remove(); box = null; return; }
    box = document.createElement('div');
    box.id = 'guion-box';
    box.style.cssText = 'position:fixed;left:2%;right:2%;bottom:2%;height:45%;z-index:99999;border:2px solid #facc15;border-radius:12px;overflow:hidden;background:#0b1120';
    const st = document.createElement('style');
    st.textContent = css.replace(/html,body\{[^}]*\}/, '').replace(/#pt-bar\{position:fixed/, '#pt-bar{position:absolute').replace(/#pt-scroll\{position:absolute/, '#guion-box #pt-scroll{position:absolute');
    document.head.append(st); document.body.append(box); build(box); render();
  }
  function open() {
    if (box) { inPage(); return; }
    if (win && !win.closed) { win.focus(); return; }
    win = window.open('', 'guion-' + m[1] + mode, 'width=860,height=700');
    if (!win) { inPage(); return; }
    win.document.title = 'Guion voz en off';
    const st = win.document.createElement('style'); st.textContent = css; win.document.head.append(st);
    build(win.document.body);
    win.document.addEventListener('keydown', e => {
      if (e.key === '+' || e.key === '=') { size = Math.min(70, size + 3); render(); return; }
      if (e.key === '-') { size = Math.max(18, size - 3); render(); return; }
      if (mode === 'practica' && ['ArrowDown', 'ArrowRight', ' ', 'PageDown'].includes(e.key)) { e.preventDefault(); step(1); return; }
      if (mode === 'practica' && ['ArrowUp', 'ArrowLeft', 'PageUp'].includes(e.key)) { e.preventDefault(); step(-1); return; }
      if (['ArrowRight', 'ArrowLeft', ' ', 'PageDown', 'PageUp', 'Home'].includes(e.key)) {   /* teoría: mueve la diapositiva */
        e.preventDefault(); document.dispatchEvent(new KeyboardEvent('keydown', { key: e.key }));
      }
    });
    render();
  }
  document.addEventListener('keydown', e => {
    if (e.ctrlKey || e.metaKey || e.altKey || /INPUT|SELECT|TEXTAREA/.test(e.target.tagName || '')) return;
    if (e.key.toLowerCase() === 'g') open();
    else if (mode === 'practica' && (win || box) && ['ArrowDown', 'ArrowUp'].includes(e.key)) { e.preventDefault(); step(e.key === 'ArrowDown' ? 1 : -1); }
  });
  window.Guion = { ir(n) { idx = Math.max(0, Math.min(items.length - 1, n)); render(); } };
})();
