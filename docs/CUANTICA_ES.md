# Computación cuántica — equipo LCA (SIS-131)

**Idioma:** Español | [English](QUANTUM_EN.md) · Código: [`quantum/bell.py`](../quantum/bell.py)

## 1. Del bit al qubit

Un **bit** vale 0 o 1. Un **qubit** es un sistema cuántico de dos niveles cuyo estado es un vector unitario:

$$|\psi\rangle = \alpha|0\rangle + \beta|1\rangle,\qquad \alpha,\beta\in\mathbb{C},\qquad |\alpha|^2+|\beta|^2=1$$

con $|0\rangle=\binom{1}{0}$ y $|1\rangle=\binom{0}{1}$. Los números $\alpha$ y $\beta$ son **amplitudes**; $|\alpha|^2$ y $|\beta|^2$ son las probabilidades de medir 0 o 1.

### Esfera de Bloch

Como la fase global no se puede medir, todo estado puro de un qubit se escribe:

$$|\psi\rangle=\cos\frac{\theta}{2}|0\rangle+e^{i\varphi}\sin\frac{\theta}{2}|1\rangle,\qquad 0\le\theta\le\pi,\; 0\le\varphi<2\pi$$

Es un punto de una esfera de radio 1: el polo norte es $|0\rangle$, el polo sur $|1\rangle$ y el ecuador contiene las superposiciones con igual probabilidad, como $|+\rangle=(|0\rangle+|1\rangle)/\sqrt2$. $\theta$ fija las probabilidades y $\varphi$ la **fase relativa**. Las compuertas de un qubit son rotaciones de la esfera.

## 2. Superposición de 2ⁿ estados

El estado de $n$ qubits vive en el producto tensorial de $n$ espacios de dos dimensiones:

$$|\psi\rangle=\sum_{x=0}^{2^n-1} c_x|x\rangle,\qquad \sum_x |c_x|^2=1$$

Describirlo en una computadora clásica requiere $2^n$ amplitudes: con $n=30$ son unos mil millones. Esto no significa que se puedan leer $2^n$ resultados: al medir sale **una sola** cadena de $n$ bits. La ventaja de un algoritmo cuántico está en usar la **interferencia** para que las amplitudes de las respuestas incorrectas se cancelen.

## 3. Compuertas unitarias

Toda compuerta es una matriz **unitaria** ($U^\dagger U=I$): conserva la probabilidad total y es **reversible** (su inversa es $U^\dagger$). En lógica clásica, en cambio, una AND pierde información y no se puede invertir.

| Compuerta | Matriz | Efecto | En la esfera de Bloch |
| --- | --- | --- | --- |
| Pauli-X | $\begin{pmatrix}0&1\\1&0\end{pmatrix}$ | NOT: $\|0\rangle\leftrightarrow\|1\rangle$ | giro de π sobre X |
| Pauli-Y | $\begin{pmatrix}0&-i\\i&0\end{pmatrix}$ | NOT con fase | giro de π sobre Y |
| Pauli-Z | $\begin{pmatrix}1&0\\0&-1\end{pmatrix}$ | cambia el signo de $\|1\rangle$ | giro de π sobre Z |
| Hadamard H | $\frac{1}{\sqrt2}\begin{pmatrix}1&1\\1&-1\end{pmatrix}$ | $\|0\rangle\to\|+\rangle$, $\|1\rangle\to\|-\rangle$ | giro de π sobre el eje (X+Z)/√2 |
| Fase S | $\begin{pmatrix}1&0\\0&i\end{pmatrix}$ | fase de 90° a $\|1\rangle$ | giro de π/2 sobre Z |
| Fase T | $\begin{pmatrix}1&0\\0&e^{i\pi/4}\end{pmatrix}$ | fase de 45° a $\|1\rangle$ | giro de π/4 sobre Z |

**CNOT** actúa sobre dos qubits: invierte el objetivo si el control vale 1. En la base $|00\rangle,|01\rangle,|10\rangle,|11\rangle$ escrita como $|\text{control, objetivo}\rangle$:

$$CNOT=\begin{pmatrix}1&0&0&0\\0&1&0&0\\0&0&0&1\\0&0&1&0\end{pmatrix}$$

H, S y CNOT generan el grupo de Clifford; al añadir T el conjunto es **universal**: aproxima cualquier operación unitaria.

## 4. Entrelazamiento y estado de Bell

Partimos de $|00\rangle$. **Paso 1**, H sobre el primer qubit:

$$(H\otimes I)|00\rangle=\frac{|00\rangle+|10\rangle}{\sqrt2}$$

**Paso 2**, CNOT con control en el primero:

$$|\Phi^+\rangle=\frac{|00\rangle+|11\rangle}{\sqrt2}$$

Este estado **no se puede factorizar**. Si fuera $(a|0\rangle+b|1\rangle)\otimes(c|0\rangle+d|1\rangle)$ haría falta $ac=bd=1/\sqrt2$ y a la vez $ad=bc=0$, lo que es imposible. Por eso se dice que los qubits están **entrelazados**: cada uno por separado da 0 o 1 al azar, pero los dos resultados siempre coinciden. Esa correlación **no sirve para enviar información** más rápido que la luz, porque nadie elige el resultado.

Los cuatro estados de Bell son $|\Phi^\pm\rangle=(|00\rangle\pm|11\rangle)/\sqrt2$ y $|\Psi^\pm\rangle=(|01\rangle\pm|10\rangle)/\sqrt2$.

## 5. Medición destructiva

Medir en la base computacional da el resultado $x$ con probabilidad $|c_x|^2$ (regla de Born) y deja el sistema en $|x\rangle$: la superposición se pierde (**colapso**) y no se recupera. Además, un estado desconocido **no se puede copiar** (teorema de no clonación). Por eso un circuito se ejecuta muchas veces (**shots**) y se estudia el histograma.

## 6. Hardware cuántico

### 6.1 Qubits superconductores frente a trampas de iones

| Aspecto | Transmón (superconductor) | Iones atrapados |
| --- | --- | --- |
| Qubit físico | Circuito con unión Josephson y un condensador grande; los dos niveles de energía más bajos | Dos niveles electrónicos o hiperfinos de un ion (Yb⁺, Ca⁺, Ba⁺) |
| Control | Pulsos de microondas (unos 4–6 GHz) | Láseres o microondas |
| Duración de compuertas | Decenas a cientos de nanosegundos | Microsegundos a milisegundos |
| Coherencia típica | Decenas a cientos de microsegundos | Segundos o más |
| Conectividad | Entre vecinos del chip | Todos con todos dentro de una cadena |
| Ambiente | Refrigerador de dilución (10–15 mK) | Ultra alto vacío, trampa electromagnética y enfriamiento láser |
| Fortaleza / límite | Rápidos y fabricables como chips / poca coherencia y mucho cableado | Muy coherentes y precisos / lentos y difíciles de escalar |

Son órdenes de magnitud, que mejoran cada año.

### 6.2 Coherencia: T₁ y T₂

La **decoherencia** es la pérdida de información cuántica por la interacción con el entorno.

- **T₁ (relajación):** tiempo en que un qubit en $|1\rangle$ decae a $|0\rangle$. La probabilidad de seguir en $|1\rangle$ es $e^{-t/T_1}$.
- **T₂ (desfase):** tiempo en que se pierde la fase relativa entre $|0\rangle$ y $|1\rangle$; la coherencia decae como $e^{-t/T_2}$. Siempre $T_2\le 2T_1$.

Un circuito solo es útil si su duración total es mucho menor que T₁ y T₂. La **corrección de errores** agrupa muchos qubits físicos para formar un qubit lógico más estable.

### 6.3 Refrigeración criogénica

Un transmón de 5 GHz tiene un salto de energía equivalente a $hf/k_B\approx 0{,}24$ K. Para que el calor no lo excite hay que estar muy por debajo: a 15 mK la población térmica de $|1\rangle$ es del orden de $e^{-16}$. Se usa un **refrigerador de dilución**, que enfría al hacer pasar ³He a una fase diluida en ⁴He, en etapas sucesivas (≈50 K, 4 K, 1 K, 100 mK y 10–15 mK en la cámara de mezcla, donde está el chip).

### 6.4 Arquitectura híbrida

```mermaid
flowchart LR
    HOST["CPU host clásica<br/>Python + Qiskit"] -->|"circuito compilado"| CTRL["Electrónica de control<br/>FPGA y generadores de pulsos"]
    CTRL -->|"pulsos de microondas<br/>líneas atenuadas"| QPU["QPU criogénica<br/>10–15 mK"]
    QPU -->|"señal de lectura<br/>amplificada"| ADC["Digitalizador"]
    ADC -->|"bits clásicos"| HOST
```

La QPU no reemplaza a la CPU: es un **coprocesador**. La CPU prepara el circuito, lo compila a las compuertas nativas, envía los pulsos, recibe los bits y decide el siguiente paso (como en los algoritmos variacionales VQE y QAOA).

### 6.5 Comparación con Von Neumann

| | Von Neumann (nuestro simulador LCA) | Computador cuántico |
| --- | --- | --- |
| Unidad de información | Bit y registros de 8 bits | Qubit; registro de $n$ qubits con $2^n$ amplitudes |
| Programa | Instrucciones en memoria; PC, IR y ciclo fetch-decode-execute-store | Secuencia de compuertas controlada desde fuera; la QPU no tiene PC ni busca instrucciones |
| Memoria | RAM, cachés, memoria virtual | No hay RAM cuántica de uso general; el estado está en los propios qubits |
| Copiar datos | Libre (`MOV`) | Prohibido para estados desconocidos |
| Operaciones | Muchas irreversibles | Unitarias y reversibles; solo la medición es irreversible |
| Lectura | No destruye el dato | Destruye la superposición |
| Errores | Muy raros | Frecuentes: ruido y decoherencia |

## 7. Código en Qiskit

Instalación y ejecución, desde la raíz del repositorio (Python 3.12):

```powershell
py -3.12 -m venv quantum\.venv
```

```powershell
quantum\.venv\Scripts\python.exe -m pip install -r quantum\requirements.txt
```

```powershell
quantum\.venv\Scripts\python.exe quantum\bell.py --seed 131 --images docs\img
```

Líneas clave de [`bell.py`](../quantum/bell.py):

| Línea | Qué hace |
| --- | --- |
| `QuantumCircuit(2, 2)` | 2 qubits y 2 bits clásicos, todos en 0 |
| `circuit.h(0)` | Superposición en q0 |
| `circuit.cx(0, 1)` | CNOT: control q0, objetivo q1 → entrelazamiento |
| `circuit.barrier()` | Impide que el compilador fusione la preparación con la medida y separa el dibujo |
| `circuit.measure([0,1], [0,1])` | Mide q0 en c0 y q1 en c1 |
| `Statevector(...)` | Calcula las probabilidades exactas sin medir |
| `AerSimulator`, `transpile`, `run(shots=1024)` | Traduce al simulador y repite 1024 veces |

![Circuito de Bell](img/Q_circuito_bell.png)

### Resultado obtenido (semilla 131, 1024 shots)

| Estado | Ideal | Conteo | Medido |
| --- | --- | --- | --- |
| 00 | 50 % | 492 | 48,0 % |
| 01 | 0 % | 0 | 0 % |
| 10 | 0 % | 0 | 0 % |
| 11 | 50 % | 532 | 52,0 % |

![Histograma de 1024 shots](img/Q_histograma_bell.png)

**Análisis.** 00 y 11 no salen exactamente 512 veces por el muestreo: la desviación estándar es $\sqrt{1024\cdot0{,}5\cdot0{,}5}=16$, así que 492/532 está a 1,25 desviaciones, algo normal. 01 y 10 son cero porque su amplitud es exactamente cero y el simulador no tiene ruido. En hardware real aparecerían con pocas cuentas por errores de compuerta, decoherencia y lectura.

**Orden de los bits.** Qiskit escribe q0 a la **derecha** (`|q1 q0⟩`). La hoja `8 Cuantica` del libro escribe q0 a la **izquierda**. Por eso, después de H y antes de CNOT, Qiskit muestra 00 y 01, y la hoja muestra 00 y 10. El estado de Bell final es igual en ambas.

## 8. Relación con el simulador LCA

La hoja `8 Cuantica` calcula las cuatro amplitudes en VBA, mide 1024 veces y envía los conteos de 00 y 11 al LCD: la CPU clásica hace de **host** que muestra el resultado. Es una simulación educativa; el entregable cuántico es el script de Qiskit.

## 9. Preguntas para la defensa

1. *¿Un qubit es 0 y 1 a la vez?* Es una superposición con amplitudes; al medir da un solo valor.
2. *¿Por qué H dos veces devuelve $|0\rangle$?* $H^2=I$: las amplitudes de $|1\rangle$ se cancelan (interferencia).
3. *¿Qué pasa si se quita el CNOT?* Solo q0 queda en superposición: salen 00 y 01 en Qiskit, sin entrelazamiento.
4. *¿Y si se quita H?* CNOT no hace nada con el control en 0: siempre 00.
5. *¿Cómo se obtiene $|\Psi^+\rangle$?* Añadiendo `circuit.x(1)` antes de medir: salen 01 y 10.
6. *¿Por qué 10–15 mK?* Para que $k_BT \ll hf$ y el calor no excite el qubit.

## Referencias

- M. Nielsen e I. Chuang, *Quantum Computation and Quantum Information*, Cambridge University Press.
- J. Koch et al., "Charge-insensitive qubit design derived from the Cooper pair box", *Phys. Rev. A* 76, 042319 (2007).
- P. Krantz et al., "A quantum engineer's guide to superconducting qubits", *Appl. Phys. Rev.* 6, 021318 (2019).
- C. Bruzewicz et al., "Trapped-ion quantum computing: Progress and challenges", *Appl. Phys. Rev.* 6, 021314 (2019).
- Documentación de Qiskit y Qiskit Aer (IBM Quantum).
