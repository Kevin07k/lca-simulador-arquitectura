# LCA — Simulador de Arquitectura de Computadoras

**Idioma:** Español | [English](README_EN.md)

<img src="assets/lca-chip.png" alt="Logo LCA de chip azul" width="160">

Proyecto final de Arquitectura de Computadoras (SIS-131), desarrollado por el equipo **LCA**: Kevin y Javier. **Versión 1.0.**

## Objetivo

Construir un simulador en Microsoft Excel con macros VBA que muestre un computador mononúcleo completo: CPU con cuatro registros y ALU, buses con buffers tri-estado y micro-palabra de control, jerarquía de caché L1I/L1D/L2, memoria virtual paginada con fallos de página, y los periféricos teclado y LCD 8x1 mapeados en RAM.

## Enlace a la planilla

**[`workbook/LCA.xlsm`](workbook/LCA.xlsm)** · [ver en GitHub](https://github.com/Kevin07k/lca-simulador-arquitectura/blob/main/workbook/LCA.xlsm) · [descarga directa](https://github.com/Kevin07k/lca-simulador-arquitectura/raw/main/workbook/LCA.xlsm).

## Estado

Versión 1.0: todas las partes están integradas. El libro tiene la hoja **LCA** (todo el simulador en un tablero de bloques, [mapa de bandas](workbook/README.md)), ocho **hojas por video** y **Logs**. `VerificarTodo` (Alt+F8, o el botón **VERIFICAR TODO** de la portada) ejecuta las 18 suites y debe mostrar `ALL PASS`; `scripts\Test-Workbook.ps1` hace lo mismo sin interfaz.

| Parte | Contenido | Guía |
| --- | --- | --- |
| P04 | 4 registros AX–DX, PC, IR, MAR, MDR, flags ZF/CF/SF y ALU | [P04](docs/P04_CPU_ALU.md) |
| P05, P05b | Buses interno/externo, buffers tri-estado (High-Z), micro-palabra de 25 señales animada | [P05](docs/P05_BUS_CONTROL.md), [P05b](docs/P05B_MICROWORD.md) |
| P06–P08 | RAM 256 B (8 marcos de 32 B), tabla de páginas de 16 entradas, fallo de página, CLOCK, swap | [P06](docs/P06_RAM.md), [P07](docs/P07_MMU.md), [P08](docs/P08_PAGE_FAULT_SWAP.md) |
| P09–P10 | Cachés L1I 8 B, L1D 8 B y L2 32 B, Hit/Miss y tasa de aciertos | [P09](docs/P09_CACHE.md), [P10](docs/P10_CACHE_PAGING.md) |
| P11 | Editor ASM, ensamblador y cargador a páginas virtuales | [P11](docs/P11_ASSEMBLER_LOADER.md) |
| P12 | Ciclo de instrucción completo e ISA | [P12](docs/P12_CPU_CYCLE.md) |
| P13–P14 | Teclado (cola de 8 B) y LCD 8x1 (video de 8 B) | [P13](docs/P13_KEYBOARD.md), [P14](docs/P14_LCD.md) |
| P15–P17 | Catálogo con los 3 programas pedidos (aritmética con bucles, eco teclado → LCD, fallos de página y caché) y 5 demos aritméticos | [P15](docs/P15_ARITHMETIC_DEMO.md), [P16](docs/P16_ECHO_DEMO.md), [P17](docs/P17_MEMORY_DEMO.md) |
| P18 | Controles CARGAR, PASO, EJECUTAR, PAUSA, RESET y paneles sincronizados | [P18](docs/P18_CONTROLS.md) |
| P19–P21 | Documentación bilingüe, regresión y guion de defensa | [ES](docs/DOCUMENTACION_TECNICA_ES.md), [EN](docs/TECHNICAL_DOCUMENTATION_EN.md), [P21](docs/P21_REGRESSION_DEFENSE.md) |

## Arquitectura

```mermaid
flowchart LR
    subgraph CPU["CPU mononúcleo"]
        REG["AX BX CX DX<br/>FLAGS ZF CF SF"]
        CTRL["PC · IR · MAR · MDR"]
        ALU["ALU<br/>ADD SUB CMP INC DEC"]
        UC["Unidad de control<br/>micro-palabra 25 señales"]
        REG --- ALU
        CTRL --- REG
        UC -.->|"En_* / Ld_*"| REG
    end
    CPU -->|"VA 9 bits"| MMU["MMU / tabla de páginas<br/>16 PTE"]
    MMU -->|"P = 0"| PAG["Fallo de página<br/>CLOCK + swap"]
    PAG <--> SWAP[("Swap<br/>15 x 32 B")]
    MMU -->|"PA 8 bits"| L1I["L1I 8 B"]
    MMU -->|"PA 8 bits"| L1D["L1D 8 B"]
    L1I --> L2["L2 32 B"]
    L1D --> L2
    L2 --> RAM[("RAM 256 B<br/>8 marcos de 32 B")]
    PAG <--> RAM
    CPU -->|"IN · En_KBD"| KBD["Teclado<br/>cola 8 B (E0–E7h)"]
    CPU -->|"OUT · Ld_LCD"| LCD["LCD 8x1<br/>video 8 B (E8–EFh)"]
```

### Camino de datos: quién conduce y quién carga

```mermaid
flowchart TB
    BUS{{"BUS INTERNO de 8 bits (direcciones: 9 bits)"}}
    PC["PC"] -->|En_PC| BUS
    IR["IR"] -->|En_IR| BUS
    MDR["MDR"] -->|En_MDR| BUS
    R["AX BX CX DX"] -->|"En_AX…En_DX"| BUS
    ALU["ALU"] -->|En_ALU| BUS
    MEM["Caché / RAM"] -->|En_MEM| BUS
    KBD["Teclado"] -->|En_KBD| BUS
    BUS -->|Ld_PC| PC
    BUS -->|Ld_IR| IR
    BUS -->|Ld_MDR| MDR
    BUS -->|Ld_MAR| MAR["MAR"]
    BUS -->|"Ld_AX…Ld_DX"| R
    BUS -->|Ld_A| A["Latch A"]
    BUS -->|Ld_LCD| LCD["LCD"]
    A --> ALU
    R -.->|"puerto del banco (operando B)"| ALU
    ALU -->|Ld_FLG| F["ZF CF SF"]
    INC["PC + 4"] -->|"Inc_PC, Ld_PC"| PC
```

### Ciclo de instrucción: cuatro fases

```mermaid
flowchart LR
    F["FETCH (T1–T3)<br/>En_PC,Ld_MAR → Mem_R,En_MEM,Ld_MDR → En_MDR,Ld_IR"] --> D["DECODE (T4)<br/>valida opcode y campos"] --> E["EXECUTE (T5…)<br/>un solo En_* por micro-paso"] --> S["STORE<br/>registro o memoria, banderas<br/>PC + 4: Ld_PC, Inc_PC"]
    D -. "error" .-> X["PARA y avisa:<br/>PC queda en la instrucción"]
```

## Micro-palabra de control: especificación bit a bit

En cada micro-paso `T` del reloj la unidad de control emite un vector `W(T) = (w0, w1, …, w24) ∈ {0,1}^25`. En la hoja se escribe en tres grupos: `w0…w9` (Enable), `w10…w20` (Load) y `w21…w24` (Control).

**Notación.** `·` = AND, `∨` = OR, `¬` = NOT, `[p]` = 1 si `p` es cierto. `r` = campo R de la instrucción, `x` = campo X, `i = 0…3` = AX, BX, CX, DX. Clases de opcode: `MOVI`={10h}, `MOVR`={11h}, `DIR`={12h,13h}, `IND`={14h,15h}, `LOAD`={12h,14h}, `STORE`={13h,15h}, `ALU`={20h–24h}, `WB`={20h,21h,23h,24h}, `J`={30h–34h}, `IN`={40h}, `OUT`={41h}. Condición de salto `c = JMP ∨ JZ·ZF ∨ JNZ·¬ZF ∨ JC·CF ∨ JS·SF`. `K` = [la cola del teclado no está vacía]. `U` = micro-paso de actualización del PC, que es el último de toda instrucción salvo `HLT`, un salto tomado y un `IN` que espera.

| Bit | Señal | Ecuación | Qué hace cuando vale 1 |
| --- | --- | --- | --- |
| w0 | `En_PC` | `T1` | PC conduce el bus |
| w1 | `En_MDR` | `T3 ∨ T7·(LOAD ∨ STORE)` | MDR conduce el bus |
| w2 | `En_IR` | `T5·(MOVI ∨ DIR ∨ J·c)` | El operando de IR conduce el bus |
| w3 | `En_AX` | `En_R(0)` | AX conduce el bus |
| w4 | `En_BX` | `En_R(1) ∨ T5·IND` | BX conduce el bus (también como registro base) |
| w5 | `En_CX` | `En_R(2)` | CX conduce el bus |
| w6 | `En_DX` | `En_R(3)` | DX conduce el bus |
| w7 | `En_ALU` | `T6·WB` | El resultado de la ALU conduce el bus |
| w8 | `En_MEM` | `T2 ∨ T6·LOAD` | La caché o la RAM conducen el bus |
| w9 | `En_KBD` | `T5·IN·K` | El teclado conduce el bus |
| w10 | `Ld_PC` | `T5·J·c ∨ U` | PC captura (del bus o del incrementador) |
| w11 | `Ld_MAR` | `T1 ∨ T5·(DIR ∨ IND)` | MAR captura la dirección |
| w12 | `Ld_MDR` | `T2 ∨ T6·(LOAD ∨ STORE)` | MDR captura el dato |
| w13 | `Ld_IR` | `T3` | IR captura la instrucción |
| w14 | `Ld_AX` | `Ld_R(0)` | AX captura el bus |
| w15 | `Ld_BX` | `Ld_R(1)` | BX captura el bus |
| w16 | `Ld_CX` | `Ld_R(2)` | CX captura el bus |
| w17 | `Ld_DX` | `Ld_R(3)` | DX captura el bus |
| w18 | `Ld_A` | `T5·ALU` | El latch A de la ALU captura el primer operando |
| w19 | `Ld_FLG` | `T6·ALU` | ZF, CF y SF capturan las banderas de la ALU |
| w20 | `Ld_LCD` | `T5·OUT` | El LCD captura el bus en la celda del cursor |
| w21 | `Mem_R` | `T2 ∨ T6·LOAD ∨ T5·IN` | Ciclo de lectura |
| w22 | `Mem_W` | `T7·STORE ∨ T5·OUT` | Ciclo de escritura |
| w23 | `IO` | `T5·(IN ∨ OUT)` | El ciclo va a E/S y no a memoria |
| w24 | `Inc_PC` | `U` | PC toma `PC + 4` del incrementador |

con `En_R(i) = T5·(MOVR·[x=i] ∨ (ALU ∨ OUT)·[r=i]) ∨ T6·STORE·[r=i]` y `Ld_R(i) = [r=i]·(T5·(MOVI ∨ MOVR ∨ IN·K) ∨ T6·WB ∨ T7·LOAD)`.

**Invariantes**, comprobadas en cada micro-paso por `MicroCheckRules`:

1. Un solo emisor: `w0 + w1 + … + w9 ≤ 1`. Los demás buffers están en **High-Z**.
2. Valor del bus: `B = Dk` si `wk = 1` (`k ≤ 9`); `B = Z` si la suma es 0.
3. `w21 · w22 = 0`.
4. Todo Load salvo `Ld_FLG` necesita una fuente: un `En_*` o `Inc_PC`. `Inc_PC = 1` exige que la suma de los `En_*` sea 0.
5. Registro con Load `l` y valor `Q`: `Q(t+1) = l·D + (1 − l)·Q(t)`.

## Memoria

Datos de 8 bits. Dirección virtual (VA) de 9 bits (512 B), dirección física (PA) de 8 bits (256 B), páginas de 32 B: `VPN = VA >> 5`, `d = VA & 1Fh`, `PA = PFN·32 + d`.

### Mapa de memoria virtual

| VA | VPN | Uso | Acceso |
| --- | --- | --- | --- |
| 000–0FFh | 0–7 | Código (64 instrucciones) | Solo fetch |
| 100–1DFh | 8–14 | Datos (224 B) | Lectura y escritura |
| 1E0–1E7h | 15 | Teclado | Solo `IN` |
| 1E8–1EFh | 15 | LCD | Solo `OUT` |
| 1F0–1FFh | 15 | Reserva de E/S | Ninguno |

### Mapa de memoria física

| PA | PFN | Uso |
| --- | --- | --- |
| 00–DFh | 0–6 | Siete marcos para las 15 páginas de código y datos |
| E0–E7h | 7 | Cola circular del teclado (8 B) |
| E8–EFh | 7 | Memoria de video del LCD (8 B) |
| F0–FFh | 7 | Reserva |

### Política de reemplazo de páginas: CLOCK

La tabla tiene 16 entradas `VPN, P, PFN, dirty, ref`. Con `P = 0` hay **fallo de página**. CLOCK es una aproximación de LRU: un puntero `h` recorre los marcos 0–6.

```mermaid
flowchart TD
    A["Fallo de página"] --> B{"¿Marco libre?"}
    B -- sí --> L["Usar el PFN libre menor"]
    B -- no --> C{"ref del marco h = 1?"}
    C -- sí --> D["ref = 0<br/>h = (h + 1) mod 7"] --> C
    C -- no --> V["Víctima = marco h<br/>h = (h + 1) mod 7"]
    V --> I["Invalidar sus líneas en L1I, L1D y L2"]
    I --> W{"dirty = 1?"}
    W -- sí --> S["Copiar 32 B al swap"] --> N
    W -- no --> N["Traer la página del swap<br/>P = 1, dirty = 0"]
    L --> N
    N --> R["Reintentar el mismo acceso:<br/>ref = 1, dirty = 1 si escribe"]
```

La víctima nunca es el PFN 7: la E/S no se pagina.

### Cachés

Mapeo directo, líneas de **8 bytes**, etiquetas físicas: `línea = PA >> 3`, `índice = línea mod N`, `etiqueta = línea div N`.

| Caché | N líneas | Tamaño | Contenido |
| --- | --- | --- | --- |
| L1I | 1 | 8 B | Instrucciones |
| L1D | 1 | 8 B | Datos |
| L2 | 4 | 32 B | Unificada |

Las escrituras son *write-through* con *write-allocate*. Un fallo en L2 cuesta 8 ciclos de lectura en el bus externo. Tasa de aciertos = `hits / (hits + misses)`.

## Hojas por video

Una hoja por cada par de videos del examen. Las hojas 1 a 6 leen y modifican **la misma máquina** que la hoja LCA: lo que se hace en una se ve en las demás (la franja **MÁQUINA COMPARTIDA** al pie). Cada una tiene su propio ejemplo.

| Hoja | Contenido | Ejemplo |
| --- | --- | --- |
| 1 Procesador | Registros en bits, ALU, banderas, memoria y LCD | Suma 5+4+3+2+1 |
| 2 Buses | Buffers tri-estado y las 25 señales por micro-paso | `ADD` y `OUT` |
| 3 Cache | Líneas L1I, L1D y L2, aciertos y fallos | Bucle que relee `[100h]` |
| 4 Memoria Virtual | 16 páginas, 8 marcos, CLOCK y swap | Programa MEMORIA |
| 5 Teclado y LCD | Teclado, cola circular y LCD 8x1 | Programa ECO |
| 6 Programas | **Crear, guardar, editar, borrar y ejecutar** (hasta 16, se guardan en el libro; el catálogo también se edita) | Catálogo |
| 7 Kanban y Git | Tarjetas que avanzan al usar las otras hojas y ramas | Árbol de commits |
| 8 Cuantica | Estado de Bell, 1024 mediciones y resultado en el LCD | H + CNOT |

Los bloques detallados que antes estaban todos en **LCA** ahora están **debajo del dibujo** de su hoja (botón **DETALLE**): 1 = P04 y P15; 2 = P05, P06 y P05b; 3 = P09 y P10; 4 = P07, P08 y P17; 5 = P13, P14 y P16; 6 = P11. **LCA** conserva la portada y la máquina completa (P12).

En las hojas 3 y 4, **PASO A PASO** recorre cada instrucción etapa por etapa (tabla de páginas, fallo, carga, cache y resultado).

La hoja 8 es una simulación educativa en VBA; no sustituye al script de Qiskit.

## Tabla de la ISA

Todas las instrucciones miden 4 bytes `[opcode, R, X, H]`. `R` = registro (0 AX, 1 BX, 2 CX, 3 DX); la dirección del operando es `256·H + X`. Los campos sin uso valen 0.

| Opcode | Mnemónico | Modo | Efecto | Flags |
| --- | --- | --- | --- | --- |
| 00h | `NOP` | implícito | Avanza | — |
| 01h | `HLT` | implícito | Detiene la ejecución | — |
| 10h | `MOV R,#imm` | inmediato | `R = imm` | — |
| 11h | `MOV R,R2` | registro | `R = R2` | — |
| 12h | `LD R,[VA]` · `MOV R,[VA]` | directo | `R = dato[VA]` | — |
| 13h | `ST [VA],R` · `MOV [VA],R` | directo | `dato[VA] = R` | — |
| 14h | `LD R,[BX]` · `MOV R,[BX]` | indirecto por registro | `R = dato[100h + BX]` | — |
| 15h | `ST [BX],R` · `MOV [BX],R` | indirecto por registro | `dato[100h + BX] = R` | — |
| 20h | `ADD R,R2` | registro | `R = R + R2` | ZF CF SF |
| 21h | `SUB R,R2` | registro | `R = R − R2` | ZF CF SF |
| 22h | `CMP R,R2` | registro | Solo flags de `R − R2` | ZF CF SF |
| 23h | `INC R` | registro | `R = R + 1` | ZF CF SF |
| 24h | `DEC R` | registro | `R = R − 1` | ZF CF SF |
| 30h | `JMP VA` | absoluto | `PC = VA` | — |
| 31h | `JZ VA` | absoluto | Salta si `ZF = 1` | — |
| 32h | `JNZ VA` | absoluto | Salta si `ZF = 0` | — |
| 33h | `JC VA` | absoluto | Salta si `CF = 1` | — |
| 34h | `JS VA` | absoluto | Salta si `SF = 1` | — |
| 40h | `IN R` | E/S | Lee la tecla más antigua (cola vacía: espera) | — |
| 41h | `OUT R` | E/S | Escribe `R` en el LCD | — |

### Modos de direccionamiento

| Modo | Dirección o valor efectivo | Ejemplo |
| --- | --- | --- |
| Inmediato | El operando es `X` | `MOV AX,#05h` |
| Registro | El operando es el registro `X` | `ADD AX,BX` |
| Directo | `EA = 256·H + X`, entre 100h y 1DFh | `LD AX,[120h]` |
| Indirecto por registro | `EA = 100h + BX`, con `BX ≤ DFh` | `ST [BX],AX` |
| Absoluto (saltos) | `PC = 256·H + X`, entre 000h y 0FCh, múltiplo de 4 | `JNZ bucle` |
| Implícito | Sin operando | `HLT` |

`BX` es el registro base: como tiene 8 bits, apunta dentro del segmento de datos que empieza en 100h. Con `BX > DFh` la CPU se detiene con `PROTECTION` sin modificar nada. Los números se escriben en hexadecimal con sufijo `h` (`0A1h`).

**Avisos de error.** El ensamblador indica línea y columna de instrucciones desconocidas y operandos fuera de rango. En ejecución, `INVALID_OPCODE`, `INVALID_ENCODING`, `INVALID_REGISTER`, `PROTECTION`, `VA_OUT_OF_RANGE`, `PC_OUT_OF_CODE`, `UNALIGNED_PC`, `INVALID_BRANCH_TARGET` y `BUS_CONTENTION` detienen la máquina.

La especificación completa está en la [documentación técnica](docs/DOCUMENTACION_TECNICA_ES.md).

## Manual de instalación

1. Requisitos: Windows y Microsoft Excel de escritorio (se probó con Excel 16). Excel en línea, Mac y LibreOffice no ejecutan estas macros.
2. Descargar [`workbook/LCA.xlsm`](workbook/LCA.xlsm) o clonar el repositorio.
3. Si Windows bloquea el archivo: clic derecho → Propiedades → **Desbloquear** → Aceptar.
4. Abrirlo y pulsar **Habilitar contenido**.
5. En la portada pulsar **VERIFICAR TODO**: debe aparecer `ALL PASS`.

![Resultado de VERIFICAR TODO](docs/img/G_portada.png)

Para el script cuántico (Python 3.10 o superior):

```powershell
python -m venv quantum\.venv
```

```powershell
quantum\.venv\Scripts\python -m pip install -r quantum\requirements.txt
```

```powershell
quantum\.venv\Scripts\python quantum\bell.py
```

## Manual de operación

### 1. Cargar y ejecutar en la máquina

En la hoja **LCA**: elegir un programa en la lista, pulsar **CARGAR** y después **PASO** (una instrucción), **EJECUTAR** (hasta `HLT`), **PAUSA** (o `Esc`) o **RESET**. El control deslizante **RETARDO** (0–2000 ms) frena la ejecución y **VELOCIDAD** cambia la animación. Todos los bloques se actualizan a la vez.

![Máquina completa: CPU, tabla de páginas, cachés, RAM, swap, teclado y LCD](docs/img/G_maquina.png)

### 2. Registros, ALU y fases

La hoja **1 Procesador** muestra los registros bit a bit, la ALU, las banderas y la fase en curso.

![Hoja 1 Procesador](docs/img/G_procesador.png)

### 3. Buses y micro-palabra

En **2 Buses**, avanzar micro-paso a micro-paso: se ilumina el único buffer que conduce y los demás quedan en High-Z.

![Hoja 2 Buses](docs/img/G_buses.png)

### 4. Caché

En **3 Cache** se ven las líneas, los aciertos y los fallos. **PASO A PASO** recorre cada etapa.

![Hoja 3 Cache](docs/img/G_cache.png)

### 5. Memoria virtual

En **4 Memoria Virtual** se ven las 16 páginas, los 8 marcos, el puntero CLOCK y el swap.

![Hoja 4 Memoria Virtual](docs/img/G_memoria_virtual.png)

### 6. Teclado y LCD

En **5 Teclado y LCD**: **CARGAR ECO**, **TECLEAR HOLA**, **EJECUTAR**. Con la cola vacía la CPU espera; el punto termina el programa.

![Hoja 5 Teclado y LCD](docs/img/G_teclado_lcd.png)

### 7. Crear, editar y borrar programas

En **6 Programas**:

| Para | Pasos |
| --- | --- |
| Crear | **NUEVO**, escribir el nombre y el código, **GUARDAR** |
| Editar | Clic en el programa de la lista, cambiar el código, **GUARDAR** |
| Borrar | Clic en el programa, **BORRAR**, confirmar |
| Recuperar el catálogo | **RESTAURAR** vuelve a crear los programas de catálogo borrados |
| Ejecutar | **ENSAMBLAR+CARGAR**, luego **PASO** o **EJECUTAR** |

Caben 16 programas y se guardan dentro del libro. La lista desplegable de la hoja **LCA** conserva siempre el catálogo original.

![Hoja 6 Programas](docs/img/G_programas.png)

Tres trazas de demostración en la [documentación técnica en español](docs/DOCUMENTACION_TECNICA_ES.md) (en inglés: [Technical documentation](docs/TECHNICAL_DOCUMENTATION_EN.md)).

## Computación cuántica

[Teoría, hardware criogénico y Qiskit](docs/CUANTICA_ES.md) · [script del estado de Bell](quantum/bell.py).

![Circuito del estado de Bell](docs/img/Q_circuito_bell.png)

## Equipo

- Kevin — [@Kevin07k](https://github.com/Kevin07k).
- Javier — [@Javiertorricos](https://github.com/Javiertorricos).
- Equipo: **LCA** ([identidad](docs/IDENTITY.md)).

## Desarrollo

Se usa `main` para versiones estables, `develop` para integración y una rama `feature/nombre/id-issue-descripcion` por tarea, con commits semánticos. El compañero revisa cada Pull Request antes de integrar. Los módulos VBA se exportan como texto para revisarlos en Git y el libro se mantiene sincronizado con el código fuente.

- [Índice de documentación](docs/README.md) · [abrir el libro y sincronizar VBA](docs/VBA_WORKFLOW.md) · [scripts](scripts/README.md).
- [Fuente VBA](src/vba/README.md), [pruebas](tests/README.md), [libro](workbook/README.md), [programas](programs/README.md).
- [Gestión del proyecto y revisión](docs/PROJECT_MANAGEMENT.md), [tablero](https://github.com/users/Kevin07k/projects/4) e [issues](https://github.com/Kevin07k/lca-simulador-arquitectura/issues).
