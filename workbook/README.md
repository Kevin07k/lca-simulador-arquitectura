# Libro / Workbook

`LCA.xlsm` es el simulador ejecutable. Abrirlo en Microsoft Excel de escritorio y habilitar macros solo si se confía en este código revisado. Nunca renombrar un `.xlsx` a `.xlsm`.

`LCA.xlsm` is the executable simulator. Open it in desktop Excel and enable macros only if you trust this reviewed code.

## Hojas / Sheets

| Hoja / Sheet | Contenido / Content (bloques / blocks) |
| --- | --- |
| `LCA` | Portada y máquina completa animada / cover and animated machine (P12) |
| `1 Procesador` | P04 CPU + diagrama / diagram, P15 |
| `2 Buses` | P05, P06, P05b |
| `3 Cache` | P09, P10 |
| `4 Memoria Virtual` | P07, P08, P17 |
| `5 Teclado y LCD` | P13, P14, P16 |
| `6 Programas` | Gestor de programas / program manager, P11 |
| `7 Kanban y Git`, `8 Cuantica` | Dibujo del tema / topic drawing |
| `Logs` | Trazas completas y último `VerificarTodo` / full traces and last test report |

En las hojas 1 a 6 el dibujo está arriba y sus bloques detallados debajo (botón **DETALLE**, desde la fila 45). Todas las hojas leen la misma máquina. / On sheets 1 to 6 the drawing is on top and its detailed blocks below; all sheets read the same machine.

**Controles (P18):** la barra de la máquina tiene la lista de programas + **CARGAR**, **PASO**, **EJECUTAR**, **PAUSA** (o Esc), **RESET**, **VELOCIDAD** y la identidad del equipo; después de cada acción se refrescan todas las vistas ([P18](../docs/P18_CONTROLS.md)). / The machine bar has the program list + LOAD, STEP, RUN, PAUSE (or Esc), RESET, speed and the team identity; every view is refreshed after each action.
El libro se abre en la **portada** (arriba a la izquierda): 10 tarjetas, una por cada parte del simulador. Sus tarjetas, la barra de navegación de la máquina y el botón **< MAQUINA** de cada bloque llevan a cualquier parte; **VISTA GENERAL** aleja el zoom para ver la portada y la máquina.

Guías: [P04](../docs/P04_INTERFACE.md), [P05](../docs/P05_BUS_CONTROL.md), [P06](../docs/P06_RAM.md), [P07](../docs/P07_MMU.md), [P08](../docs/P08_PAGE_FAULT_SWAP.md), [P09](../docs/P09_CACHE.md), [P10](../docs/P10_CACHE_PAGING.md), [P11](../docs/P11_ASSEMBLER_LOADER.md), [P12](../docs/P12_CPU_CYCLE.md), [P13](../docs/P13_KEYBOARD.md), [P14](../docs/P14_LCD.md), [P15](../docs/P15_ARITHMETIC_DEMO.md), [P16](../docs/P16_ECHO_DEMO.md), [P17](../docs/P17_MEMORY_DEMO.md), [P18](../docs/P18_CONTROLS.md).

`ConstruirLca` (Alt+F8) reconstruye el tablero y la hoja Logs. `VerificarInstalacion` escribe `VBA OK - P03` en la línea de estado de la portada.

## Mantener libro y fuente alineados / Keep workbook and source aligned

La fuente de verdad del código es `src/vba`. Para regenerar el libro: `scripts\Build-Workbook.ps1 -BuildPanels -InPlace` (también incrusta el logo de `assets/lca-chip.png` en la portada); para comprobarlo: `scripts\Test-Workbook.ps1` o `VerificarTodo`. Procedimiento manual: [VBA_WORKFLOW.md](../docs/VBA_WORKFLOW.md). `LCA.build.xlsm` es una salida local ignorada por Git.

The source of truth for code is `src/vba`. Rebuild with `Build-Workbook.ps1 -BuildPanels -InPlace` and verify with `Test-Workbook.ps1` or `VerificarTodo`.
