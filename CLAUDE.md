# CLAUDE.md

Guía para Claude Code en este repositorio.

## Proyecto

**LCA — Simulador de Arquitectura de Computadoras** (SIS-131, segundo parcial). Equipo LCA: Kevin y Javier. Versión 1.0.

Simulador en Excel + VBA de un computador mononúcleo: CPU (AX–DX, PC, IR, MAR, MDR, flags ZF/CF/SF, ALU), buses con buffers tri-estado y micro-palabra de 25 señales, cachés L1I/L1D/L2, memoria virtual paginada (512 B virtual, 256 B física, CLOCK + swap), teclado y LCD 8x1 mapeados en RAM (PFN 7).

## Estructura

- `workbook/LCA.xlsm` — libro final (hojas `LCA` y `Logs`). `LCA.build.xlsm` es salida de build, ignorada por git.
- `src/vba/` — módulos VBA exportados como texto (fuente de verdad para revisar en Git).
- `programs/` — programas ASM del catálogo (`arith`, `echo`, `memoria`).
- `tests/` — suites de pruebas (17, ejecutadas por `VerificarTodo`).
- `scripts/` — PowerShell: `Build-Workbook.ps1`, `Export-Modules.ps1`, `Test-Workbook.ps1`, `LcaModules.ps1`.
- `docs/` — guías por parte (P04–P21), documentación técnica ES/EN, `VBA_WORKFLOW.md`, `PROJECT_MANAGEMENT.md`.

## Comandos

Requiere Windows + Excel de escritorio.

- Pruebas sin interfaz: `scripts\Test-Workbook.ps1` (debe terminar en `ALL PASS`).
- Exportar módulos VBA del libro a `src/vba`: `scripts\Export-Modules.ps1`.
- Reconstruir el libro desde `src/vba`: `scripts\Build-Workbook.ps1`.
- Dentro de Excel: botón **VERIFICAR TODO** o macro `VerificarTodo` (Alt+F8).

## Convenciones

- Idioma: documentación y mensajes en español; hay versión en inglés (`README_EN.md`, `docs/TECHNICAL_DOCUMENTATION_EN.md`). Mantener ambas sincronizadas.
- Git: `main` estable, `develop` integración, ramas `feature/nombre/id-issue-descripcion`, commits semánticos (`feat:`, `fix:`, `docs:`…). Cada PR lo revisa el compañero.
- Tras cambiar VBA, mantener libro y `src/vba` sincronizados (ver `docs/VBA_WORKFLOW.md`) y correr `VerificarTodo`.
- ISA: instrucciones de 4 bytes `[opcode, R, X, H]`; dirección = `256·H + X`. Tabla completa en `README.md`.
- Regla de bus: un solo `En_*` conduce por micro-paso; los demás en High-Z.
- Archivos `.xlsm` son binarios: no editar a mano ni resolver conflictos con merge de texto.
