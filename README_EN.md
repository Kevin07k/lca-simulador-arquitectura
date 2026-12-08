# LCA — Computer Architecture Simulator

**Language:** English | [Español](README.md)

<img src="assets/lca-chip.png" alt="LCA blue chip logo" width="160">

Computer Architecture (SIS-131) final project, developed by team **LCA**: Kevin and Javier. **Version 1.0.**

## Objective

Build a Microsoft Excel simulator with VBA macros that shows a complete single-core computer: a CPU with four registers and an ALU, buses with tri-state buffers and a control micro-word, an L1I/L1D/L2 cache hierarchy, paged virtual memory with page faults, and keyboard and 8x1 LCD peripherals mapped into RAM.

## Workbook link

**[`workbook/LCA.xlsm`](workbook/LCA.xlsm)** · [view on GitHub](https://github.com/Kevin07k/lca-simulador-arquitectura/blob/main/workbook/LCA.xlsm) · [direct download](https://github.com/Kevin07k/lca-simulador-arquitectura/raw/main/workbook/LCA.xlsm).

## Status

Version 1.0: every part is integrated. The workbook has **LCA** (cover and whole machine, [band map](workbook/README.md)), eight [sheets per video](#sheets-per-video) and **Logs**. `VerificarTodo` (Alt+F8, or the **VERIFICAR TODO** cover button) runs all 18 suites and must show `ALL PASS`; `scripts\Test-Workbook.ps1` does the same headless.

| Part | Content | Guide |
| --- | --- | --- |
| P04 | 4 registers AX–DX, PC, IR, MAR, MDR, ZF/CF/SF flags and ALU | [P04](docs/P04_CPU_ALU.md) |
| P05, P05b | Internal/external buses, tri-state buffers (High-Z), animated 25-signal micro-word | [P05](docs/P05_BUS_CONTROL.md), [P05b](docs/P05B_MICROWORD.md) |
| P06–P08 | 256 B RAM (8 frames of 32 B), 16-entry page table, page fault, CLOCK, swap | [P06](docs/P06_RAM.md), [P07](docs/P07_MMU.md), [P08](docs/P08_PAGE_FAULT_SWAP.md) |
| P09–P10 | L1I 8 B, L1D 8 B and L2 32 B caches, Hit/Miss and hit rate | [P09](docs/P09_CACHE.md), [P10](docs/P10_CACHE_PAGING.md) |
| P11 | ASM editor, assembler and loader into virtual pages | [P11](docs/P11_ASSEMBLER_LOADER.md) |
| P12 | Full instruction cycle and ISA | [P12](docs/P12_CPU_CYCLE.md) |
| P13–P14 | Keyboard (8 B queue) and 8x1 LCD (8 B video) | [P13](docs/P13_KEYBOARD.md), [P14](docs/P14_LCD.md) |
| P15–P17 | Catalogue with the 3 required programs (arithmetic with loops, keyboard → LCD echo, page faults and cache misses) and 5 arithmetic demos | [P15](docs/P15_ARITHMETIC_DEMO.md), [P16](docs/P16_ECHO_DEMO.md), [P17](docs/P17_MEMORY_DEMO.md) |
| P18 | LOAD, STEP, RUN, PAUSE, RESET controls and synchronized panels | [P18](docs/P18_CONTROLS.md) |
| P19–P21 | Bilingual documentation, regression and defense script | [ES](docs/DOCUMENTACION_TECNICA_ES.md), [EN](docs/TECHNICAL_DOCUMENTATION_EN.md), [P21](docs/P21_REGRESSION_DEFENSE.md) |

## Architecture

```mermaid
flowchart LR
    subgraph CPU["Single-core CPU"]
        REG["AX BX CX DX<br/>FLAGS ZF CF SF"]
        CTRL["PC · IR · MAR · MDR"]
        ALU["ALU<br/>ADD SUB CMP INC DEC"]
        UC["Control unit<br/>25-signal micro-word"]
        REG --- ALU
        CTRL --- REG
        UC -.->|"En_* / Ld_*"| REG
    end
    CPU -->|"VA 9 bits"| MMU["MMU / page table<br/>16 PTEs"]
    MMU -->|"P = 0"| PAG["Page fault<br/>CLOCK + swap"]
    PAG <--> SWAP[("Swap<br/>15 x 32 B")]
    MMU -->|"PA 8 bits"| L1I["L1I 8 B"]
    MMU -->|"PA 8 bits"| L1D["L1D 8 B"]
    L1I --> L2["L2 32 B"]
    L1D --> L2
    L2 --> RAM[("RAM 256 B<br/>8 frames of 32 B")]
    PAG <--> RAM
    CPU -->|"IN · En_KBD"| KBD["Keyboard<br/>8 B queue (E0–E7h)"]
    CPU -->|"OUT · Ld_LCD"| LCD["LCD 8x1<br/>8 B video (E8–EFh)"]
```

### Datapath: who drives and who loads

```mermaid
flowchart TB
    BUS{{"8-bit INTERNAL BUS (addresses: 9 bits)"}}
    PC["PC"] -->|En_PC| BUS
    IR["IR"] -->|En_IR| BUS
    MDR["MDR"] -->|En_MDR| BUS
    R["AX BX CX DX"] -->|"En_AX…En_DX"| BUS
    ALU["ALU"] -->|En_ALU| BUS
    MEM["Cache / RAM"] -->|En_MEM| BUS
    KBD["Keyboard"] -->|En_KBD| BUS
    BUS -->|Ld_PC| PC
    BUS -->|Ld_IR| IR
    BUS -->|Ld_MDR| MDR
    BUS -->|Ld_MAR| MAR["MAR"]
    BUS -->|"Ld_AX…Ld_DX"| R
    BUS -->|Ld_A| A["Latch A"]
    BUS -->|Ld_LCD| LCD["LCD"]
    A --> ALU
    R -.->|"register-file port (operand B)"| ALU
    ALU -->|Ld_FLG| F["ZF CF SF"]
    INC["PC + 4"] -->|"Inc_PC, Ld_PC"| PC
```

### Instruction cycle: four phases

```mermaid
flowchart LR
    F["FETCH (T1–T3)<br/>En_PC,Ld_MAR → Mem_R,En_MEM,Ld_MDR → En_MDR,Ld_IR"] --> D["DECODE (T4)<br/>checks opcode and fields"] --> E["EXECUTE (T5…)<br/>one En_* per micro-step"] --> S["STORE<br/>register or memory, flags<br/>PC + 4: Ld_PC, Inc_PC"]
    D -. "error" .-> X["STOP with a message:<br/>PC stays on the instruction"]
```

## Control micro-word: bit-by-bit specification

On every clock micro-step `T` the control unit emits a vector `W(T) = (w0, w1, …, w24) ∈ {0,1}^25`. The sheet writes it in three groups: `w0…w9` (Enable), `w10…w20` (Load) and `w21…w24` (Control).

**Notation.** `·` = AND, `∨` = OR, `¬` = NOT, `[p]` = 1 when `p` is true. `r` = the instruction's R field, `x` = X field, `i = 0…3` = AX, BX, CX, DX. Opcode classes: `MOVI`={10h}, `MOVR`={11h}, `DIR`={12h,13h}, `IND`={14h,15h}, `LOAD`={12h,14h}, `STORE`={13h,15h}, `ALU`={20h–24h}, `WB`={20h,21h,23h,24h}, `J`={30h–34h}, `IN`={40h}, `OUT`={41h}. Branch condition `c = JMP ∨ JZ·ZF ∨ JNZ·¬ZF ∨ JC·CF ∨ JS·SF`. `K` = [the keyboard queue is not empty]. `U` = the PC update micro-step, the last one of every instruction except `HLT`, a taken branch and a waiting `IN`.

| Bit | Signal | Equation | Effect when 1 |
| --- | --- | --- | --- |
| w0 | `En_PC` | `T1` | PC drives the bus |
| w1 | `En_MDR` | `T3 ∨ T7·(LOAD ∨ STORE)` | MDR drives the bus |
| w2 | `En_IR` | `T5·(MOVI ∨ DIR ∨ J·c)` | IR's operand drives the bus |
| w3 | `En_AX` | `En_R(0)` | AX drives the bus |
| w4 | `En_BX` | `En_R(1) ∨ T5·IND` | BX drives the bus (also as base register) |
| w5 | `En_CX` | `En_R(2)` | CX drives the bus |
| w6 | `En_DX` | `En_R(3)` | DX drives the bus |
| w7 | `En_ALU` | `T6·WB` | The ALU result drives the bus |
| w8 | `En_MEM` | `T2 ∨ T6·LOAD` | Cache or RAM drives the bus |
| w9 | `En_KBD` | `T5·IN·K` | The keyboard drives the bus |
| w10 | `Ld_PC` | `T5·J·c ∨ U` | PC latches (bus or incrementer) |
| w11 | `Ld_MAR` | `T1 ∨ T5·(DIR ∨ IND)` | MAR latches the address |
| w12 | `Ld_MDR` | `T2 ∨ T6·(LOAD ∨ STORE)` | MDR latches the data |
| w13 | `Ld_IR` | `T3` | IR latches the instruction |
| w14 | `Ld_AX` | `Ld_R(0)` | AX latches the bus |
| w15 | `Ld_BX` | `Ld_R(1)` | BX latches the bus |
| w16 | `Ld_CX` | `Ld_R(2)` | CX latches the bus |
| w17 | `Ld_DX` | `Ld_R(3)` | DX latches the bus |
| w18 | `Ld_A` | `T5·ALU` | The ALU's A latch takes the first operand |
| w19 | `Ld_FLG` | `T6·ALU` | ZF, CF and SF latch the ALU flags |
| w20 | `Ld_LCD` | `T5·OUT` | The LCD latches the bus into the cursor cell |
| w21 | `Mem_R` | `T2 ∨ T6·LOAD ∨ T5·IN` | Read cycle |
| w22 | `Mem_W` | `T7·STORE ∨ T5·OUT` | Write cycle |
| w23 | `IO` | `T5·(IN ∨ OUT)` | The cycle goes to I/O, not memory |
| w24 | `Inc_PC` | `U` | PC takes `PC + 4` from the incrementer |

where `En_R(i) = T5·(MOVR·[x=i] ∨ (ALU ∨ OUT)·[r=i]) ∨ T6·STORE·[r=i]` and `Ld_R(i) = [r=i]·(T5·(MOVI ∨ MOVR ∨ IN·K) ∨ T6·WB ∨ T7·LOAD)`.

**Invariants**, checked on every micro-step by `MicroCheckRules`:

1. One driver only: `w0 + w1 + … + w9 ≤ 1`. Every other buffer is in **High-Z**.
2. Bus value: `B = Dk` when `wk = 1` (`k ≤ 9`); `B = Z` when the sum is 0.
3. `w21 · w22 = 0`.
4. Every Load except `Ld_FLG` needs a source: one `En_*` or `Inc_PC`. `Inc_PC = 1` requires the `En_*` sum to be 0.
5. A register with Load `l` and value `Q`: `Q(t+1) = l·D + (1 − l)·Q(t)`.

## Memory

8-bit data. 9-bit virtual address (VA, 512 B), 8-bit physical address (PA, 256 B), 32 B pages: `VPN = VA >> 5`, `d = VA & 1Fh`, `PA = PFN·32 + d`.

### Virtual memory map

| VA | VPN | Use | Access |
| --- | --- | --- | --- |
| 000–0FFh | 0–7 | Code (64 instructions) | Fetch only |
| 100–1DFh | 8–14 | Data (224 B) | Read and write |
| 1E0–1E7h | 15 | Keyboard | `IN` only |
| 1E8–1EFh | 15 | LCD | `OUT` only |
| 1F0–1FFh | 15 | Reserved I/O | None |

### Physical memory map

| PA | PFN | Use |
| --- | --- | --- |
| 00–DFh | 0–6 | Seven frames for the 15 code and data pages |
| E0–E7h | 7 | Keyboard circular queue (8 B) |
| E8–EFh | 7 | LCD video memory (8 B) |
| F0–FFh | 7 | Reserved |

### Page replacement policy: CLOCK

The table has 16 entries `VPN, P, PFN, dirty, ref`. `P = 0` raises a **page fault**. CLOCK approximates LRU: a hand `h` walks frames 0–6.

```mermaid
flowchart TD
    A["Page fault"] --> B{"Free frame?"}
    B -- yes --> L["Use the lowest free PFN"]
    B -- no --> C{"ref of frame h = 1?"}
    C -- yes --> D["ref = 0<br/>h = (h + 1) mod 7"] --> C
    C -- no --> V["Victim = frame h<br/>h = (h + 1) mod 7"]
    V --> I["Invalidate its lines in L1I, L1D and L2"]
    I --> W{"dirty = 1?"}
    W -- yes --> S["Copy 32 B to swap"] --> N
    W -- no --> N["Load the page from swap<br/>P = 1, dirty = 0"]
    L --> N
    N --> R["Retry the same access:<br/>ref = 1, dirty = 1 on a write"]
```

PFN 7 is never the victim: I/O is not paged.

### Caches

Direct mapped, **8-byte** lines, physical tags: `line = PA >> 3`, `index = line mod N`, `tag = line div N`.

| Cache | N lines | Size | Content |
| --- | --- | --- | --- |
| L1I | 1 | 8 B | Instructions |
| L1D | 1 | 8 B | Data |
| L2 | 4 | 32 B | Unified |

Writes are *write-through* with *write-allocate*. An L2 miss costs 8 read cycles on the external bus. Hit rate = `hits / (hits + misses)`.

## Sheets per video

One sheet for each video pair of the exam. Sheets 1 to 6 read and change **the same machine** as the LCA sheet: what is done on one shows on the others (the **shared machine** strip at the bottom). Each has its own example.

| Sheet | Content | Example |
| --- | --- | --- |
| 1 Procesador | Registers as bits, ALU, flags, memory and LCD | Sum 5+4+3+2+1 |
| 2 Buses | Tri-state buffers and the 25 signals per micro-step | `ADD` and `OUT` |
| 3 Cache | L1I, L1D and L2 lines, hits and misses | Loop re-reading `[100h]` |
| 4 Memoria Virtual | 16 pages, 8 frames, CLOCK and swap | MEMORIA program |
| 5 Teclado y LCD | Keyboard, circular queue and 8x1 LCD | ECO program |
| 6 Programas | **Create, save, edit, delete and run** (up to 16, stored in the workbook; the catalogue is editable too) | Catalogue |
| 7 Kanban y Git | Cards that advance as the other sheets are used, and branches | Commit tree |
| 8 Cuantica | Bell state, 1024 shots and result on the LCD | H + CNOT |

The detailed blocks that used to be all on **LCA** are now **below the drawing** of their sheet (**DETALLE** button): 1 = P04 and P15; 2 = P05, P06 and P05b; 3 = P09 and P10; 4 = P07, P08 and P17; 5 = P13, P14 and P16; 6 = P11. **LCA** keeps the cover and the whole machine (P12).

On sheets 3 and 4, **PASO A PASO** walks each instruction stage by stage (page table, fault, load, cache and result).

Sheet 8 is an educational VBA simulation; it does not replace the Qiskit script. `VerificarTodo` now runs 18 suites.

## ISA table

Every instruction is 4 bytes `[opcode, R, X, H]`. `R` = register (0 AX, 1 BX, 2 CX, 3 DX); the operand address is `256·H + X`. Unused fields are 0.

| Opcode | Mnemonic | Mode | Effect | Flags |
| --- | --- | --- | --- | --- |
| 00h | `NOP` | implied | Advance | — |
| 01h | `HLT` | implied | Stop execution | — |
| 10h | `MOV R,#imm` | immediate | `R = imm` | — |
| 11h | `MOV R,R2` | register | `R = R2` | — |
| 12h | `LD R,[VA]` · `MOV R,[VA]` | direct | `R = data[VA]` | — |
| 13h | `ST [VA],R` · `MOV [VA],R` | direct | `data[VA] = R` | — |
| 14h | `LD R,[BX]` · `MOV R,[BX]` | register indirect | `R = data[100h + BX]` | — |
| 15h | `ST [BX],R` · `MOV [BX],R` | register indirect | `data[100h + BX] = R` | — |
| 20h | `ADD R,R2` | register | `R = R + R2` | ZF CF SF |
| 21h | `SUB R,R2` | register | `R = R − R2` | ZF CF SF |
| 22h | `CMP R,R2` | register | Flags of `R − R2` only | ZF CF SF |
| 23h | `INC R` | register | `R = R + 1` | ZF CF SF |
| 24h | `DEC R` | register | `R = R − 1` | ZF CF SF |
| 30h | `JMP VA` | absolute | `PC = VA` | — |
| 31h | `JZ VA` | absolute | Jump if `ZF = 1` | — |
| 32h | `JNZ VA` | absolute | Jump if `ZF = 0` | — |
| 33h | `JC VA` | absolute | Jump if `CF = 1` | — |
| 34h | `JS VA` | absolute | Jump if `SF = 1` | — |
| 40h | `IN R` | I/O | Read the oldest key (empty queue: waits) | — |
| 41h | `OUT R` | I/O | Write `R` to the LCD | — |

### Addressing modes

| Mode | Effective address or value | Example |
| --- | --- | --- |
| Immediate | The operand is `X` | `MOV AX,#05h` |
| Register | The operand is register `X` | `ADD AX,BX` |
| Direct | `EA = 256·H + X`, from 100h to 1DFh | `LD AX,[120h]` |
| Register indirect | `EA = 100h + BX`, with `BX ≤ DFh` | `ST [BX],AX` |
| Absolute (branches) | `PC = 256·H + X`, from 000h to 0FCh, multiple of 4 | `JNZ loop` |
| Implied | No operand | `HLT` |

`BX` is the base register: being 8 bits wide, it points inside the data segment that starts at 100h. With `BX > DFh` the CPU stops with `PROTECTION` and changes nothing. Numbers are hexadecimal with an `h` suffix (`0A1h`).

**Error alerts.** The assembler reports line and column of unknown instructions and out-of-range operands. At run time `INVALID_OPCODE`, `INVALID_ENCODING`, `INVALID_REGISTER`, `PROTECTION`, `VA_OUT_OF_RANGE`, `PC_OUT_OF_CODE`, `UNALIGNED_PC`, `INVALID_BRANCH_TARGET` and `BUS_CONTENTION` stop the machine.

The full specification is in the [technical documentation](docs/TECHNICAL_DOCUMENTATION_EN.md).

## Installation manual

1. Requirements: Windows and desktop Microsoft Excel (tested with Excel 16). Excel for the web, Mac and LibreOffice do not run these macros.
2. Download [`workbook/LCA.xlsm`](workbook/LCA.xlsm) or clone the repository.
3. If Windows blocks the file: right-click → Properties → **Unblock** → OK.
4. Open it and click **Enable content**.
5. On the cover click **VERIFICAR TODO**: `ALL PASS` must appear.

![VERIFICAR TODO result](docs/img/G_portada.png)

For the quantum script (Python 3.10 or later):

```powershell
python -m venv quantum\.venv
```

```powershell
quantum\.venv\Scripts\python -m pip install -r quantum\requirements.txt
```

```powershell
quantum\.venv\Scripts\python quantum\bell.py
```

## Operation manual

The workbook's buttons are in Spanish; the manual quotes them as they appear.

### 1. Load and run on the machine

On sheet **LCA**: pick a program in the list, click **CARGAR** (load) and then **PASO** (step), **EJECUTAR** (run until `HLT`), **PAUSA** (or `Esc`) or **RESET**. The **RETARDO** slider (0–2000 ms) slows execution down and **VELOCIDAD** changes the animation. Every block updates together.

![Whole machine: CPU, page table, caches, RAM, swap, keyboard and LCD](docs/img/G_maquina.png)

### 2. Registers, ALU and phases

Sheet **1 Procesador** shows the registers bit by bit, the ALU, the flags and the current phase.

![Sheet 1 Processor](docs/img/G_procesador.png)

### 3. Buses and micro-word

On **2 Buses**, advance one micro-step at a time: the only conducting buffer lights up and the rest stay in High-Z.

![Sheet 2 Buses](docs/img/G_buses.png)

### 4. Cache

**3 Cache** shows the lines, hits and misses. **PASO A PASO** walks every stage.

![Sheet 3 Cache](docs/img/G_cache.png)

### 5. Virtual memory

**4 Memoria Virtual** shows the 16 pages, 8 frames, the CLOCK hand and swap.

![Sheet 4 Virtual memory](docs/img/G_memoria_virtual.png)

### 6. Keyboard and LCD

On **5 Teclado y LCD**: **CARGAR ECO**, **TECLEAR HOLA**, **EJECUTAR**. With an empty queue the CPU waits; the period ends the program.

![Sheet 5 Keyboard and LCD](docs/img/G_teclado_lcd.png)

### 7. Create, edit and delete programs

On **6 Programas**:

| To | Steps |
| --- | --- |
| Create | **NUEVO** (new), type name and code, **GUARDAR** (save) |
| Edit | Click the program in the list, change the code, **GUARDAR** |
| Delete | Click the program, **BORRAR**, confirm |
| Bring back the catalogue | **RESTAURAR** recreates deleted catalogue programs |
| Run | **ENSAMBLAR+CARGAR**, then **PASO** or **EJECUTAR** |

It holds 16 programs, stored inside the workbook. The drop-down on sheet **LCA** always keeps the original catalogue.

![Sheet 6 Programs](docs/img/G_programas.png)

Three demo traces are in the [English technical documentation](docs/TECHNICAL_DOCUMENTATION_EN.md) (Spanish: [Documentación técnica](docs/DOCUMENTACION_TECNICA_ES.md)).

## Quantum computing

[Theory, cryogenic hardware and Qiskit](docs/QUANTUM_EN.md) · [Bell state script](quantum/bell.py).

![Bell state circuit](docs/img/Q_circuito_bell.png)

## Team

- Kevin — [@Kevin07k](https://github.com/Kevin07k).
- Javier — [@Javiertorricos](https://github.com/Javiertorricos).
- Team: **LCA** ([identity](docs/IDENTITY.md)).

## Development

`main` holds stable versions, `develop` is for integration, and each task has its own `feature/name/issue-id-description` branch with semantic commits. The teammate reviews every Pull Request before integration. VBA modules are exported as text for Git review and the workbook stays synchronized with the source.

- [Documentation index](docs/README.md) · [open the workbook and synchronize VBA](docs/VBA_WORKFLOW.md) · [scripts](scripts/README.md).
- [VBA source](src/vba/README.md), [tests](tests/README.md), [workbook](workbook/README.md), [programs](programs/README.md).
- [Project management and review](docs/PROJECT_MANAGEMENT.md), [board](https://github.com/users/Kevin07k/projects/4) and [issues](https://github.com/Kevin07k/lca-simulador-arquitectura/issues).
