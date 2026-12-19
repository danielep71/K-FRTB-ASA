# SPDX-License-Identifier: MIT
"""The mosaic of the Cover sheet (#611).

The build writes a mosaic of filled cells on the right of the Cover sheet:
``M_Setup.CoverMosaicFill`` gives the fill of each cell, from a fixed seed, and
``M_Setup.BuildCover`` writes it. This module computes the same fills, so that
``tests/test_cover.py`` fails when the cover of the template differs from them.

The mosaic has ``ROWS`` rows from row ``FIRST_ROW`` and ``COLUMNS`` columns from
column ``FIRST_COLUMN``. Each cell draws two numbers from a Park-Miller
generator (multiplier 16807, modulus 2**31 - 1), in row order, from ``SEED``:

* the shade grows from left to right, ``column * 10 // COLUMNS - 3`` plus the
  first number modulo 3; below 0 the cell has no fill, above 7 it takes the
  darkest shade of ``PALETTE``;
* within four cells of the left, top and bottom edges a cell stays empty when
  the second number modulo 4 is not below its distance to the edge, so the
  mosaic fades out there;
* elsewhere one cell in nine stays empty, when the second number divided by 4
  is a multiple of 9.

Integer arithmetic only, so that Visual Basic and Python give the same fills.
"""

from __future__ import annotations

SEED = 611
FIRST_ROW = 1
ROWS = 24
FIRST_COLUMN = 5
COLUMNS = 30
FADE = 4
MODULUS = 2147483647
#: White to 265A99 in seven steps, then 1F3864, the palette of the workbook
PALETTE = ("E9EEF5", "CFDBE9", "B1C4DA", "8EA9CA", "678CB8", "4471A7", "265A99", "1F3864")


def next_random(state: int) -> int:
    """The next state of the generator, by Schrage's method, as the Visual Basic code computes it."""
    high, low = divmod(state, 127773)
    state = 16807 * low - 2836 * high
    return state + MODULUS if state <= 0 else state


def fills(seed: int = SEED) -> dict[tuple[int, int], str]:
    """The fill of each filled cell of the mosaic, by (sheet row, sheet column), as RRGGBB."""
    state = seed
    result: dict[tuple[int, int], str] = {}
    for row in range(ROWS):
        for column in range(COLUMNS):
            state = next_random(state)
            first = state
            state = next_random(state)
            second = state
            shade = column * 10 // COLUMNS - 3 + first % 3
            if shade < 0:
                continue
            edge = min(column, row, ROWS - 1 - row)
            if edge < FADE:
                if second % 4 >= edge:
                    continue
            elif (second // 4) % 9 == 0:
                continue
            result[(FIRST_ROW + row, FIRST_COLUMN + column)] = PALETTE[min(shade, len(PALETTE) - 1)]
    return result
