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
      photo: "",
      role: { es: "Desarrollador (Dev) y QA", en: "Developer (Dev) and QA" },
      bio: { es: "", en: "" }
    },
    {
      name: "Javier",
      github: "Javiertorricos",
      photo: "",
      role: { es: "Desarrollador (Dev) y QA", en: "Developer (Dev) and QA" },
      bio: { es: "", en: "" }
    }
  ],

  slides: "",

  videoPairs: [
    { title: { es: "Von Neumann y ciclo de instrucción", en: "Von Neumann and the instruction cycle" }, theory: "", practice: "" },
    { title: { es: "Buses y micro-palabra de control", en: "Buses and the control micro-word" }, theory: "https://www.youtube.com/watch?v=wuIhOxtbNrQ", practice: "" },
    { title: { es: "Memoria caché", en: "Cache memory" }, theory: "https://www.youtube.com/watch?v=01eq4bHYHac", practice: "" },
    { title: { es: "Memoria virtual", en: "Virtual memory" }, theory: "https://www.youtube.com/watch?v=Xmi1ISW5oKI", practice: "" },
    { title: { es: "Teclado y LCD", en: "Keyboard and LCD" }, theory: "", practice: "" },
    { title: { es: "Programas y CRUD", en: "Programs and CRUD" }, theory: "", practice: "" },
    { title: { es: "Kanban y Gitflow", en: "Kanban and Gitflow" }, theory: "", practice: "" },
    { title: { es: "Computación cuántica", en: "Quantum computing" }, theory: "https://www.youtube.com/watch?v=GBlwsTYV1_Y", practice: "" }
  ]
};
