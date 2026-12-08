from typing import Dict, Iterable, Tuple


def merit_positions(rows: Iterable[Tuple[int, float, float]]) -> Dict[int, int]:
    ordered = sorted(rows, key=lambda row: (-row[1], -row[2], row[0]))
    return {roll: position for position, (roll, _, _) in enumerate(ordered, 1)}
