"""Sequential ddmin adapted from Andreas Zeller's The Debugging Book.

The upstream function and the license for this adaptation are identified in
THIRD_PARTY.md. Each sequence element here is an original table row index.
"""

from typing import Callable, Tuple

Rows = Tuple[int, ...]


def ddmin(rows: Rows, reproduces: Callable[[Rows], bool]) -> Rows:
    """Precondition: the complete input already reproduces the target."""
    if not rows or reproduces(()):
        return ()

    granularity = 2
    while len(rows) >= 2:
        width = len(rows) // granularity
        for start in range(0, len(rows), width):
            complement = rows[:start] + rows[start + width:]
            if reproduces(complement):
                rows = complement
                granularity = max(2, min(len(rows), granularity - 1))
                break
        else:
            if granularity == len(rows):
                break
            granularity = min(len(rows), granularity * 2)
    return rows
