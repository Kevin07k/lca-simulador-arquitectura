# Quantum computing — LCA team (SIS-131)

**Language:** [Español](CUANTICA_ES.md) | English · Code: [`quantum/bell.py`](../quantum/bell.py)

## 1. From bit to qubit

A **bit** is 0 or 1. A **qubit** is a two-level quantum system whose state is a unit vector:

$$|\psi\rangle = \alpha|0\rangle + \beta|1\rangle,\qquad \alpha,\beta\in\mathbb{C},\qquad |\alpha|^2+|\beta|^2=1$$

with $|0\rangle=\binom{1}{0}$ and $|1\rangle=\binom{0}{1}$. The numbers $\alpha$ and $\beta$ are **amplitudes**; $|\alpha|^2$ and $|\beta|^2$ are the probabilities of reading 0 or 1.

### Bloch sphere

Global phase cannot be measured, so every pure one-qubit state can be written as:

$$|\psi\rangle=\cos\frac{\theta}{2}|0\rangle+e^{i\varphi}\sin\frac{\theta}{2}|1\rangle,\qquad 0\le\theta\le\pi,\; 0\le\varphi<2\pi$$

This is a point on a sphere of radius 1: the north pole is $|0\rangle$, the south pole $|1\rangle$, and the equator holds the equal-probability superpositions such as $|+\rangle=(|0\rangle+|1\rangle)/\sqrt2$. $\theta$ sets the probabilities and $\varphi$ the **relative phase**. One-qubit gates are rotations of the sphere.

## 2. Superposition of 2ⁿ states

The state of $n$ qubits lives in the tensor product of $n$ two-dimensional spaces:

$$|\psi\rangle=\sum_{x=0}^{2^n-1} c_x|x\rangle,\qquad \sum_x |c_x|^2=1$$

A classical computer needs $2^n$ amplitudes to describe it: for $n=30$ that is about a billion. This does not mean that $2^n$ results can be read: a measurement returns **one** string of $n$ bits. A quantum algorithm gains by using **interference** so that the amplitudes of wrong answers cancel.

## 3. Unitary gates

Every gate is a **unitary** matrix ($U^\dagger U=I$): it preserves total probability and is **reversible** (its inverse is $U^\dagger$). A classical AND gate, in contrast, loses information and cannot be inverted.

| Gate | Matrix | Effect | On the Bloch sphere |
| --- | --- | --- | --- |
| Pauli-X | $\begin{pmatrix}0&1\\1&0\end{pmatrix}$ | NOT: $\|0\rangle\leftrightarrow\|1\rangle$ | π rotation about X |
| Pauli-Y | $\begin{pmatrix}0&-i\\i&0\end{pmatrix}$ | NOT with phase | π rotation about Y |
| Pauli-Z | $\begin{pmatrix}1&0\\0&-1\end{pmatrix}$ | flips the sign of $\|1\rangle$ | π rotation about Z |
| Hadamard H | $\frac{1}{\sqrt2}\begin{pmatrix}1&1\\1&-1\end{pmatrix}$ | $\|0\rangle\to\|+\rangle$, $\|1\rangle\to\|-\rangle$ | π rotation about (X+Z)/√2 |
| Phase S | $\begin{pmatrix}1&0\\0&i\end{pmatrix}$ | 90° phase on $\|1\rangle$ | π/2 rotation about Z |
| Phase T | $\begin{pmatrix}1&0\\0&e^{i\pi/4}\end{pmatrix}$ | 45° phase on $\|1\rangle$ | π/4 rotation about Z |

**CNOT** acts on two qubits: it flips the target when the control is 1. In the basis $|00\rangle,|01\rangle,|10\rangle,|11\rangle$ written as $|\text{control, target}\rangle$:

$$CNOT=\begin{pmatrix}1&0&0&0\\0&1&0&0\\0&0&0&1\\0&0&1&0\end{pmatrix}$$

H, S and CNOT generate the Clifford group; adding T makes the set **universal**: it approximates any unitary operation.

## 4. Entanglement and the Bell state

Start from $|00\rangle$. **Step 1**, H on the first qubit:

$$(H\otimes I)|00\rangle=\frac{|00\rangle+|10\rangle}{\sqrt2}$$

**Step 2**, CNOT controlled by the first qubit:

$$|\Phi^+\rangle=\frac{|00\rangle+|11\rangle}{\sqrt2}$$

This state **cannot be factorised**. If it were $(a|0\rangle+b|1\rangle)\otimes(c|0\rangle+d|1\rangle)$ we would need $ac=bd=1/\sqrt2$ and also $ad=bc=0$, which is impossible. The qubits are therefore **entangled**: each one alone gives 0 or 1 at random, yet both results always match. This correlation **cannot send information** faster than light, because nobody chooses the outcome.

The four Bell states are $|\Phi^\pm\rangle=(|00\rangle\pm|11\rangle)/\sqrt2$ and $|\Psi^\pm\rangle=(|01\rangle\pm|10\rangle)/\sqrt2$.

## 5. Destructive measurement

Measuring in the computational basis returns $x$ with probability $|c_x|^2$ (Born rule) and leaves the system in $|x\rangle$: the superposition is lost (**collapse**) and cannot be recovered. An unknown state also **cannot be copied** (no-cloning theorem). That is why a circuit is run many times (**shots**) and its histogram is studied.

## 6. Quantum hardware

### 6.1 Superconducting qubits vs trapped ions

| Aspect | Transmon (superconducting) | Trapped ions |
| --- | --- | --- |
| Physical qubit | Circuit with a Josephson junction and a large capacitor; its two lowest energy levels | Two electronic or hyperfine levels of an ion (Yb⁺, Ca⁺, Ba⁺) |
| Control | Microwave pulses (about 4–6 GHz) | Lasers or microwaves |
| Gate duration | Tens to hundreds of nanoseconds | Microseconds to milliseconds |
| Typical coherence | Tens to hundreds of microseconds | Seconds or more |
| Connectivity | Neighbours on the chip | All to all within one chain |
| Environment | Dilution refrigerator (10–15 mK) | Ultra-high vacuum, electromagnetic trap and laser cooling |
| Strength / limit | Fast and built as chips / short coherence and heavy wiring | Very coherent and accurate / slow and hard to scale |

These are orders of magnitude, and they improve every year.

### 6.2 Coherence: T₁ and T₂

**Decoherence** is the loss of quantum information through interaction with the environment.

- **T₁ (relaxation):** time scale for a qubit in $|1\rangle$ to decay to $|0\rangle$. The probability of still being in $|1\rangle$ is $e^{-t/T_1}$.
- **T₂ (dephasing):** time scale for losing the relative phase between $|0\rangle$ and $|1\rangle$; coherence decays as $e^{-t/T_2}$. Always $T_2\le 2T_1$.

A circuit is useful only if its total duration is much shorter than T₁ and T₂. **Error correction** groups many physical qubits into one more stable logical qubit.

### 6.3 Cryogenic cooling

A 5 GHz transmon has an energy gap equivalent to $hf/k_B\approx 0.24$ K. To keep heat from exciting it we must be far below that: at 15 mK the thermal population of $|1\rangle$ is of the order of $e^{-16}$. A **dilution refrigerator** cools by moving ³He into a phase diluted in ⁴He, in successive stages (≈50 K, 4 K, 1 K, 100 mK and 10–15 mK at the mixing chamber, where the chip sits).

### 6.4 Hybrid architecture

```mermaid
flowchart LR
    HOST["Classical host CPU<br/>Python + Qiskit"] -->|"compiled circuit"| CTRL["Control electronics<br/>FPGA and pulse generators"]
    CTRL -->|"microwave pulses<br/>attenuated lines"| QPU["Cryogenic QPU<br/>10–15 mK"]
    QPU -->|"amplified<br/>readout signal"| ADC["Digitiser"]
    ADC -->|"classical bits"| HOST
```

The QPU does not replace the CPU: it is a **co-processor**. The CPU prepares the circuit, compiles it to native gates, sends the pulses, receives the bits and decides the next step (as in the variational algorithms VQE and QAOA).

### 6.5 Comparison with Von Neumann

| | Von Neumann (our LCA simulator) | Quantum computer |
| --- | --- | --- |
| Information unit | Bit and 8-bit registers | Qubit; an $n$-qubit register with $2^n$ amplitudes |
| Program | Instructions in memory; PC, IR and fetch-decode-execute-store cycle | Gate sequence driven from outside; the QPU has no PC and fetches nothing |
| Memory | RAM, caches, virtual memory | No general-purpose quantum RAM; the state lives in the qubits |
| Copying data | Free (`MOV`) | Forbidden for unknown states |
| Operations | Many are irreversible | Unitary and reversible; only measurement is irreversible |
| Reading | Does not destroy the datum | Destroys the superposition |
| Errors | Very rare | Frequent: noise and decoherence |

## 7. Qiskit code

Install and run from the repository root (Python 3.12):

```powershell
py -3.12 -m venv quantum\.venv
```

```powershell
quantum\.venv\Scripts\python.exe -m pip install -r quantum\requirements.txt
```

```powershell
quantum\.venv\Scripts\python.exe quantum\bell.py --seed 131 --images docs\img
```

Key lines of [`bell.py`](../quantum/bell.py):

| Line | What it does |
| --- | --- |
| `QuantumCircuit(2, 2)` | 2 qubits and 2 classical bits, all 0 |
| `circuit.h(0)` | Superposition on q0 |
| `circuit.cx(0, 1)` | CNOT: control q0, target q1 → entanglement |
| `circuit.barrier()` | Stops the compiler from merging preparation and measurement, and splits the drawing |
| `circuit.measure([0,1], [0,1])` | Measures q0 into c0 and q1 into c1 |
| `Statevector(...)` | Exact probabilities without measuring |
| `AerSimulator`, `transpile`, `run(shots=1024)` | Compiles for the simulator and repeats 1024 times |

![Bell circuit](img/Q_circuito_bell.png)

### Observed result (seed 131, 1024 shots)

| State | Ideal | Count | Measured |
| --- | --- | --- | --- |
| 00 | 50 % | 492 | 48.0 % |
| 01 | 0 % | 0 | 0 % |
| 10 | 0 % | 0 | 0 % |
| 11 | 50 % | 532 | 52.0 % |

![Histogram of 1024 shots](img/Q_histograma_bell.png)

**Analysis.** 00 and 11 are not exactly 512 because of sampling: the standard deviation is $\sqrt{1024\cdot0.5\cdot0.5}=16$, so 492/532 is 1.25 deviations away, which is normal. 01 and 10 are zero because their amplitude is exactly zero and the simulator is noiseless. On real hardware a few counts would appear because of gate errors, decoherence and readout errors.

**Bit order.** Qiskit writes q0 on the **right** (`|q1 q0⟩`). Sheet `8 Cuantica` of the workbook writes q0 on the **left**. So, after H and before CNOT, Qiskit shows 00 and 01 while the sheet shows 00 and 10. The final Bell state is the same in both.

## 8. Link with the LCA simulator

Sheet `8 Cuantica` computes the four amplitudes in VBA, measures 1024 times and sends the 00 and 11 counts to the LCD: the classical CPU acts as the **host** that shows the result. It is an educational simulation; the quantum deliverable is the Qiskit script.

## 9. Defense questions

1. *Is a qubit 0 and 1 at once?* It is a superposition with amplitudes; a measurement returns a single value.
2. *Why does H twice return $|0\rangle$?* $H^2=I$: the amplitudes of $|1\rangle$ cancel (interference).
3. *What if CNOT is removed?* Only q0 is in superposition: Qiskit shows 00 and 01, with no entanglement.
4. *And if H is removed?* CNOT does nothing with a control at 0: always 00.
5. *How do you get $|\Psi^+\rangle$?* Add `circuit.x(1)` before measuring: 01 and 10 appear.
6. *Why 10–15 mK?* So that $k_BT \ll hf$ and heat does not excite the qubit.

## References

- M. Nielsen and I. Chuang, *Quantum Computation and Quantum Information*, Cambridge University Press.
- J. Koch et al., "Charge-insensitive qubit design derived from the Cooper pair box", *Phys. Rev. A* 76, 042319 (2007).
- P. Krantz et al., "A quantum engineer's guide to superconducting qubits", *Appl. Phys. Rev.* 6, 021318 (2019).
- C. Bruzewicz et al., "Trapped-ion quantum computing: Progress and challenges", *Appl. Phys. Rev.* 6, 021314 (2019).
- Qiskit and Qiskit Aer documentation (IBM Quantum).
