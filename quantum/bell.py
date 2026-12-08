"""Estado de Bell |Φ+> = (|00> + |11>)/√2  /  Bell state, SIS-131, equipo LCA.

H sobre q0 crea la superposición y CNOT (control q0, objetivo q1) entrelaza.
H on q0 creates the superposition and CNOT (control q0, target q1) entangles.

Uso / usage:
    python bell.py                 # 1024 shots, resultado aleatorio / random result
    python bell.py --seed 7        # resultado repetible / repeatable result
    python bell.py --images DIR    # guarda circuito e histograma / saves circuit and histogram
"""
import argparse
from pathlib import Path

from qiskit import QuantumCircuit, transpile
from qiskit.quantum_info import Statevector
from qiskit_aer import AerSimulator

SHOTS = 1024
STATES = ("00", "01", "10", "11")


def bell_circuit() -> QuantumCircuit:
    """Dos qubits y dos bits clásicos / two qubits and two classical bits."""
    circuit = QuantumCircuit(2, 2)
    circuit.h(0)                      # |00> -> (|00> + |01>)/√2   (q0 es el bit derecho / rightmost bit)
    circuit.cx(0, 1)                  # (|00> + |11>)/√2
    circuit.barrier()                 # separa preparación y medida / splits preparation from readout
    circuit.measure([0, 1], [0, 1])   # colapso: cada shot da 00 o 11 / each shot gives 00 or 11
    return circuit


def ideal_probabilities(circuit: QuantumCircuit) -> dict:
    """Probabilidades exactas |amplitud|² antes de medir / exact probabilities before measuring."""
    state = Statevector(circuit.remove_final_measurements(inplace=False))
    found = state.probabilities_dict()
    return {s: float(found.get(s, 0.0)) for s in STATES}


def run(circuit: QuantumCircuit, shots: int = SHOTS, seed: int | None = None) -> dict:
    """Muestreo en AerSimulator / sampling on AerSimulator."""
    simulator = AerSimulator(seed_simulator=seed)
    compiled = transpile(circuit, simulator)
    counts = simulator.run(compiled, shots=shots).result().get_counts()
    return {s: counts.get(s, 0) for s in STATES}


def save_images(circuit: QuantumCircuit, counts: dict, folder: Path) -> None:
    import matplotlib
    matplotlib.use("Agg")             # sin ventana / no window
    from qiskit.visualization import plot_histogram

    folder.mkdir(parents=True, exist_ok=True)
    circuit.draw("mpl").savefig(folder / "Q_circuito_bell.png", dpi=160, bbox_inches="tight")
    plot_histogram(counts, title=f"Bell |Φ+>, {sum(counts.values())} shots").savefig(
        folder / "Q_histograma_bell.png", dpi=160, bbox_inches="tight")


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--shots", type=int, default=SHOTS)
    parser.add_argument("--seed", type=int, default=None)
    parser.add_argument("--images", type=Path, default=None)
    args = parser.parse_args()

    circuit = bell_circuit()
    print(circuit.draw("text"))
    ideal = ideal_probabilities(circuit)
    counts = run(circuit, args.shots, args.seed)

    print("\nestado/state   ideal    medido/measured   conteo/count")
    for s in STATES:
        print(f"    |{s}>       {ideal[s]:6.1%}   {counts[s] / args.shots:10.1%}      {counts[s]:8d}")

    # El estado de Bell nunca produce 01 ni 10 en un simulador sin ruido.
    # The Bell state never yields 01 or 10 on a noiseless simulator.
    if counts["01"] or counts["10"]:
        raise SystemExit("ERROR: apareció 01 o 10 / 01 or 10 appeared")
    print("\nOK: P(01) = P(10) = 0")

    if args.images:
        save_images(circuit, counts, args.images)
        print(f"Imágenes en / images in: {args.images}")


if __name__ == "__main__":
    main()
