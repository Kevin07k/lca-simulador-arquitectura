/* Datos pendientes del portal / Pending portal data.
 *
 * Rellenar solo con datos reales. Mientras un campo esté vacío (""), el portal
 * muestra un marcador "PENDIENTE" en su lugar.
 * Fill in with real data only. While a field is empty (""), the portal shows a
 * "PENDING" marker instead.
 *
 * photo  : ruta relativa a docs/, p. ej. "img/foto-kevin.jpg" (foto formal).
 * role   : { es: "...", en: "..." }
 * bio    : { es: "...", en: "..." }
 * video  : enlace o ID de YouTube. Subir los subtítulos (ES/EN) en YouTube;
 *          el portal pide que se muestren activados.
 *          YouTube link or ID. Upload the ES/EN subtitles on YouTube; the
 *          portal asks for them to be shown.
 * slides : enlace https o ruta relativa a docs/.
 */
window.LCA_DATA = {
  team: [
    {
      name: "Kevin",
      github: "Kevin07k",
      photo: "img/foto-kevin.jpg",
      role: { es: "Desarrollador (Dev) y QA", en: "Developer (Dev) and QA" },
      bio: { es: "Estudiante de Ingeniería de Software en la UCB San Pablo, sede Santa Cruz. En el equipo LCA desarrolla y prueba el simulador de arquitectura de computadoras en Excel y VBA, y prepara las cápsulas de video del proyecto.", en: "Software Engineering student at UCB San Pablo, Santa Cruz campus. In team LCA he develops and tests the computer-architecture simulator in Excel and VBA, and prepares the project video capsules." }
    },
    {
      name: "Javier",
      github: "Javiertorricos",
      photo: "img/foto-javier.jpg",
      role: { es: "Desarrollador (Dev) y QA", en: "Developer (Dev) and QA" },
      bio: { es: "Estudiante de Ingeniería de Software en la UCB San Pablo, sede Santa Cruz. En el equipo LCA desarrolla y prueba el simulador de arquitectura de computadoras en Excel y VBA, y revisa el código y la documentación del proyecto.", en: "Software Engineering student at UCB San Pablo, Santa Cruz campus. In team LCA he develops and tests the computer-architecture simulator in Excel and VBA, and reviews the project code and documentation." }
    }
  ],

  slides: "diapositivas/",

  videoPairs: [
    { title: { es: "Von Neumann y ciclo de instrucción", en: "Von Neumann and the instruction cycle" }, theory: "https://youtu.be/_Qsci13M-MI", practice: "https://youtu.be/yMlsqs5Fw4A" },
    { title: { es: "Buses y micro-palabra de control", en: "Buses and the control micro-word" }, theory: "https://www.youtube.com/watch?v=wuIhOxtbNrQ", practice: "https://youtu.be/XUYhiQZpIBk" },
    { title: { es: "Memoria caché", en: "Cache memory" }, theory: "https://www.youtube.com/watch?v=01eq4bHYHac", practice: "https://youtu.be/6T8Wj2rSHpU" },
    { title: { es: "Memoria virtual", en: "Virtual memory" }, theory: "https://www.youtube.com/watch?v=Xmi1ISW5oKI", practice: "https://youtu.be/8mebGOPc2Nk" },
    { title: { es: "Teclado y LCD", en: "Keyboard and LCD" }, theory: "https://youtu.be/JQq1Baq-0Wg", practice: "https://youtu.be/gwjwEsHKeaM" },
    { title: { es: "Programas y CRUD", en: "Programs and CRUD" }, theory: "https://youtu.be/2Iuvk89MNxg", practice: "https://youtu.be/e-CqtMJ8NWA" },
    { title: { es: "Kanban y Gitflow", en: "Kanban and Gitflow" }, theory: "https://youtu.be/eKpAmdQAUyo", practice: "https://youtu.be/HZ_joo0y5bw" },
    { title: { es: "Computación cuántica", en: "Quantum computing" }, theory: "https://www.youtube.com/watch?v=GBlwsTYV1_Y", practice: "https://youtu.be/vC4z9hI9it0" }
  ]
};
