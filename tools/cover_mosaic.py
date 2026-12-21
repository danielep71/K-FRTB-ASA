# SPDX-License-Identifier: MPL-2.0
# This Source Code Form is subject to the terms of the Mozilla Public License,
# v. 2.0. If a copy of the MPL was not distributed with this file, You can
# obtain one at https://mozilla.org/MPL/2.0/.
"""The mosaic of the Cover sheet (#611).

The build fills a mosaic of small square cells on the right of the Cover sheet:
``M_Setup.CoverMosaicFills`` gives the fill of each cell, from a fixed seed,
and ``M_Setup.PaintCoverMosaic`` writes it. This module computes the same
fills, so that ``tests/test_cover.py`` fails when the cover of the template
differs from them.

The mosaic has ``ROWS`` rows from row ``FIRST_ROW`` and ``COLUMNS`` columns from
column ``FIRST_COLUMN``, cut into tiles of ``TILE_ROWS`` by ``TILE_COLUMNS``
cells:

* each tile draws one number from a Park-Miller generator (multiplier 16807,
  modulus 2**31 - 1), tile row by tile row, from ``SEED``. Its shade, in
  thousandths, is the middle of its tile column on a scale that darkens from
  left to right, moved by up to ``JITTER`` either way by the number;
* each cell takes the darkness of its tile, past the first step of ``STEPS``,
  times a weight that fades the mosaic out over ``FADE_LEFT`` cells on the
  left, ``FADE_RIGHT`` on the right, ``FADE_TOP`` at the top and
  ``FADE_BOTTOM`` at the bottom, along a smooth step;
* the darkness is rounded to the nearest of ``SHADES`` shades, spaced closer
  near white, and the shade picks its color between the two nearest of
  ``STEPS``. The lightest shade is white: the cell has no fill.

The workbook keeps few colors: LibreOffice, which saves the template, merges
the colors of a workbook that uses more than its palette holds, those of the
other sheets included.

Integer arithmetic only, on values that are never negative, so that Visual
Basic and Python give the same fills.
"""

from __future__ import annotations

SEED = 611
FIRST_ROW = 1
ROWS = 86
FIRST_COLUMN = 52
COLUMNS = 140
TILE_ROWS = 6
TILE_COLUMNS = 8
FADE_LEFT = 44
FADE_RIGHT = 6
FADE_TOP = 3
FADE_BOTTOM = 5
JITTER = 170
SHADES = 24
MODULUS = 2147483647
#: White, then steel blue from the lightest step to the darkest
STEPS = ("FFFFFF", "DCE3EA", "BCC9D5", "9CAFC0", "7D95AB", "5F7C98", "45678A", "2F5579", "1F486F")


def next_random(state: int) -> int:
    """The next state of the generator, by Schrage's method, as the Visual Basic code computes it."""
    high, low = divmod(state, 127773)
    state = 16807 * low - 2836 * high
    return state + MODULUS if state <= 0 else state


def smooth(step: int, steps: int) -> int:
    """The smooth step of step / steps, in thousandths: 0 at 0, 1000 from steps on."""
    if step >= steps:
        return 1000
    return (3 * step * step * steps - 2 * step * step * step) * 1000 // (steps * steps * steps)


def shade_position(level: int) -> int:
    """Where a shade sits between white (0) and the darkest step (1000): closer together near white."""
    return level * level * 1000 // ((SHADES - 1) * (SHADES - 1))


def shade_level(darkness: int) -> int:
    """The shade nearest to a darkness in thousandths."""
    level = 0
    for candidate in range(1, SHADES):
        if 2 * darkness < shade_position(candidate - 1) + shade_position(candidate):
            break
        level = candidate
    return level


def shade_color(level: int) -> str:
    """The color of a shade, between the two nearest steps, as RRGGBB."""
    span = len(STEPS) - 1
    position = shade_position(level) * span
    index = min(position // 1000, span - 1)
    part = position - index * 1000
    low, high = STEPS[index], STEPS[index + 1]
    return "".join(f"{(int(low[k:k + 2], 16) * (1000 - part) + int(high[k:k + 2], 16) * part) // 1000:02X}"
                   for k in (0, 2, 4))


def tile_shades(seed: int = SEED) -> list[list[int]]:
    """The shade of each tile, in thousandths, by tile row and tile column."""
    across = (COLUMNS + TILE_COLUMNS - 1) // TILE_COLUMNS
    down = (ROWS + TILE_ROWS - 1) // TILE_ROWS
    state = seed
    shades = []
    for _ in range(down):
        line = []
        for tile in range(across):
            state = next_random(state)
            shade = (2 * tile + 1) * 1000 // (2 * across) + state % (2 * JITTER + 1) - JITTER
            line.append(max(0, min(1000, shade)))
        shades.append(line)
    return shades


def fills(seed: int = SEED) -> dict[tuple[int, int], str]:
    """The fill of each filled cell of the mosaic, by (sheet row, sheet column), as RRGGBB."""
    shades = tile_shades(seed)
    result: dict[tuple[int, int], str] = {}
    for row in range(ROWS):
        vertical = smooth(row + 1, FADE_TOP) * smooth(ROWS - row, FADE_BOTTOM) // 1000
        for column in range(COLUMNS):
            weight = smooth(column + 1, FADE_LEFT) * smooth(COLUMNS - column, FADE_RIGHT) // 1000 * vertical // 1000
            darkness = (1000 + 7 * shades[row // TILE_ROWS][column // TILE_COLUMNS]) // 8 * weight // 1000
            level = shade_level(darkness)
            if level > 0:
                result[(FIRST_ROW + row, FIRST_COLUMN + column)] = shade_color(level)
    return result
