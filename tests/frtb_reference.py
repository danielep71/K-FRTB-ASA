"""Independent reference implementation of the prototype's FRTB-SA scope.

Written separately from the VBA engine (matrix formulation with numpy) so
that both can be reconciled on the same workbook. It reads parameters and
inputs from a workbook produced by the VBA setup (openpyxl, .xlsx) or takes
them as plain Python structures in unit tests.

Scope: SBM delta/vega/curvature for GIRR, CSR non-securitization, CSR
securitization not included and included in the ACTP, equity, commodity and FX
under three correlation scenarios; DRC non-securitization and securitization
(outside and in the ACTP); residual risk add-on. References are to the CRR, Articles 325c to 325ay; a MAR
paragraph is cited where a reading comes from the Basel text or its FAQs.
"""

from __future__ import annotations

import math
import re
from collections import OrderedDict, defaultdict
from collections.abc import Mapping
from dataclasses import dataclass, field
from typing import Any, TypedDict

import numpy as np

RISK_CLASSES = ("GIRR", "CSR_NS", "CSR_SEC_NCTP", "CSR_SEC_CTP", "EQ", "COM", "FX")
COMPONENTS = ("DELTA", "VEGA", "CURVATURE")
SCENARIOS = ("LOW", "MEDIUM", "HIGH")
EPS = 1e-6


# ---------------------------------------------------------------------------
# Parameters
# ---------------------------------------------------------------------------
class CsrBucket(TypedDict):
    rating: str
    group: str
    type: str
    rw: float


class CsrSecBucket(TypedDict):
    type: str       # TRANCHE or OTHER
    rw: float


class CsrCtpBucket(TypedDict):
    rating: str     # a group of CSR_SEC_CTP_GAMMA_RATING
    group: str      # a group of CSR_GAMMA_SECTOR
    type: str       # NAME or OTHER
    rw: float


class EqBucket(TypedDict):
    type: str
    rw_spot: float
    rw_repo: float
    rho: float


class ComBucket(TypedDict):
    rw: float
    rho: float
    div: float      # divisor of the tenor correlation (Delegated Regulation (EU) 2026/1221, Article 495r)


@dataclass
class Params:
    reporting_ccy: str = "EUR"
    girr_specified_on: bool = False
    fx_specified_on: bool = False
    fx_curv_divisor_on: bool = False
    fx_curv_divisor_all_on: bool = False
    market_risk_multiplier: float = 1.0  # SETTINGS, MARKET_RISK_MULTIPLIER (Article 495v)
    # SETTINGS, COM_SPOT_TENOR (#669): CRR puts a commodity tenor of 0 on SPOT_VERTEX, MAR keeps it at 0
    com_spot_tenor: str = "CRR"
    # SETTINGS, OFFSHORE_CCY_MAP (#669): the currency rows of CURRENCY_MAP apply only while it is on
    offshore_ccy_map: bool = True
    currencies: set[str] = field(default_factory=set)  # CURRENCIES: the GIRR and FX buckets a run accepts (#532)
    # CURRENCY_MAP (#640): a code a GIRR or FX bucket may name, read as a currency or given to a commodity bucket
    currency_map: dict[str, str] = field(default_factory=dict)
    currency_map_com: dict[str, str] = field(default_factory=dict)
    sbm_multiplier: float = 1.0  # AGGREGATION, SBM_MULTIPLIER (Article 495s(1))
    high_mult: float = 1.25
    low_mult: float = 0.75
    vega_alpha: float = 0.01
    vega_weights: list[tuple[str, str, float]] = field(default_factory=list)  # (class, bucket or *, weight)
    vertices: dict[str, list[float]] = field(default_factory=dict)
    girr_rw: dict[float, float] = field(default_factory=dict)
    girr: dict[str, float] = field(default_factory=dict)
    girr_specified: set[str] = field(default_factory=set)
    girr_inflation_factor: str = "CURRENCY"  # one inflation risk factor per CURRENCY or per CURVE
    girr_xccy_bases: set[str] = field(default_factory=set)  # admitted cross-currency bases; none admits all
    girr_gamma_pairs: dict[tuple[str, str], float] = field(default_factory=dict)  # ccy_pair -> gamma
    csr_buckets: dict[str, CsrBucket] = field(default_factory=dict)  # b -> dict
    csr: dict[str, float] = field(default_factory=dict)
    csr_sector: dict[tuple[str, str], float] = field(default_factory=dict)  # (g1, g2) -> gamma
    csr_rating: dict[tuple[str, str], float] = field(default_factory=dict)  # (r1, r2) -> rating factor
    csr_sec_buckets: dict[str, CsrSecBucket] = field(default_factory=dict)  # non-ACTP securitization, b -> dict
    csr_sec: dict[str, float] = field(default_factory=dict)  # RHO_TRANCHE, RHO_TENOR, RHO_BASIS, GAMMA
    csr_sec_other_added: bool = True  # OTHER_ADDED: bucket 25 outside the square root (Article 325ao(2))
    csr_ctp_buckets: dict[str, CsrCtpBucket] = field(default_factory=dict)  # ACTP securitization, b -> dict
    csr_ctp: dict[str, float] = field(default_factory=dict)  # RHO_NAME, RHO_TENOR, RHO_BASIS
    csr_ctp_rating: dict[tuple[str, str], float] = field(default_factory=dict)  # (r1, r2) -> rating factor
    eq_buckets: dict[str, EqBucket] = field(default_factory=dict)
    eq: dict[str, float] = field(default_factory=dict)
    eq_gamma: dict[tuple[str, str], float] = field(default_factory=dict)
    com_buckets: dict[str, ComBucket] = field(default_factory=dict)
    com: dict[str, float] = field(default_factory=dict)
    com_gamma: dict[tuple[str, str], float] = field(default_factory=dict)
    fx: dict[str, float] = field(default_factory=dict)
    fx_pairs: set[str] = field(default_factory=set)
    fx_first_order_crosses: bool = False  # a cross of two currencies listed against USD counts as listed
    fx_rw_pairs: dict[tuple[str, str], tuple[str, float]] = field(default_factory=dict)  # ccy_pair -> (method, value)
    drc_rw: dict[str, float] = field(default_factory=dict)
    drc_seniority: dict[str, tuple[int, float]] = field(default_factory=dict)  # name -> (rank, lgd)
    drc: dict[str, float] = field(default_factory=dict)
    drc_equity_any_maturity: bool = False  # DRC_PARAMS, EQUITY_ANY_MATURITY
    drc_buckets: list[str] = field(default_factory=list)
    drc_sec: dict[str, float] = field(default_factory=dict)  # DRC_SEC_PARAMS: RW_FACTOR, ACTP_NEGATIVE_FACTOR
    drc_sec_buckets: list[str] = field(default_factory=list)  # DRC_SEC_BUCKETS, in table order
    rrao_rw: dict[str, float] = field(default_factory=dict)
    rrao_multiplier: dict[str, float] = field(default_factory=dict)


# Numeric text as CORE_Util accepts it: optional sign, ASCII digits with an
# optional "." and an optional exponent, spaces around it at most. Commas,
# grouping, "_", "inf", "nan" and trailing text are not numbers, nor is a
# value beyond the Double range. Booleans and dates are not numbers.
_NUMERIC_TEXT = re.compile(r"[+-]?(\d*)(?:\.(\d*))?(?:[eE][+-]?\d+)?", re.ASCII)


def _number(v):
    """Value of a number or numeric text, or None when it is not a number."""
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    if not isinstance(v, str):
        return None
    s = v.strip(" ")
    m = _NUMERIC_TEXT.fullmatch(s)
    if not m or not (m.group(1) or m.group(2)):
        return None
    x = float(s)
    return x if math.isfinite(x) else None


def _label(v) -> str:
    """Bucket label; a non-integral number matches no bucket instead of being rounded."""
    if v is None:
        return ""
    s = str(v).strip().upper()
    x = _number(v)
    if x is None:
        return s
    return str(int(x)) if x == int(x) else f"NON-INTEGER {s}"


def _text(v) -> str:
    return "" if v is None else str(v).strip().upper()


def _num(v, default: float = 0.0) -> float:
    x = _number(v)
    return default if x is None else x


def _is_num(v) -> bool:
    return _number(v) is not None


def _blank_or_num(v) -> bool:
    return v is None or (isinstance(v, str) and v.strip() == "") or _is_num(v)


def _bool(v) -> bool:
    if isinstance(v, bool):
        return v
    return _text(v) in ("TRUE", "YES", "Y", "1", "-1")


def _flag(v):
    """An optional TRUE/FALSE input: False when blank, None for anything else.

    Only a Boolean or the text TRUE or FALSE is accepted; aliases such as YES,
    N or 1 are rejected (#144).
    """
    if v is None or (isinstance(v, str) and not v.strip()):
        return False
    if isinstance(v, bool):
        return v
    if isinstance(v, str):
        return {"TRUE": True, "FALSE": False}.get(_text(v))
    return None


FIRST_COL = 2  # tables start in column C (0-based index 2)
FIRST_DATA_ROW = 6  # input and output tables: header in row 5, data from row 6


def _flag_cell(cell) -> Any:
    """The value of a cell as the run reads it: a number under a TRUE/FALSE format is a flag.

    LibreOffice saves a Boolean cell as 1 or 0 with its number format, and the run reads it as
    TRUE or FALSE.
    """
    value = cell.value
    fmt = str(getattr(cell, "number_format", "")).upper()
    if not isinstance(value, bool) and isinstance(value, (int, float)) and "TRUE" in fmt and "FALSE" in fmt:
        return value != 0
    return value


def _tables(ws, flags: bool = False) -> dict[str, tuple[list[Any], list[list[Any]]]]:
    """Return {TAG: (header, rows)} for every block whose heading starts with "[TAG]"; with flags, a
    number under a TRUE/FALSE format reads as a flag."""
    if flags:
        rows = [[_flag_cell(c) for c in r] + [None] * 40 for r in ws.iter_rows()]
    else:
        rows = [list(r) + [None] * 40 for r in ws.iter_rows(values_only=True)]
    out = {}
    for i, r in enumerate(rows):
        c0 = r[FIRST_COL]
        if isinstance(c0, str) and c0.startswith("[") and "]" in c0:
            header = []
            for v in rows[i + 1][FIRST_COL:]:
                if v is None or str(v).strip() == "":
                    break
                header.append(v)
            data = []
            j = i + 2
            # A table ends at a blank first cell or at the tag of the next table
            while j < len(rows) and rows[j][FIRST_COL] not in (None, "") and not str(rows[j][FIRST_COL]).startswith("["):
                data.append(rows[j][FIRST_COL : FIRST_COL + len(header)])
                j += 1
            out[c0[1 : c0.index("]")].upper()] = (header, data)
    return out


def _kv(tables, tag) -> dict[str, Any]:
    """The values of a Code | Value table; the first row of a key wins, as in the VBA."""
    values: dict[str, Any] = {}
    for r in tables[tag][1]:
        values.setdefault(_text(r[0]), r[1])
    return values


def _matrix(tables, tag, key) -> dict[tuple[Any, Any], float]:
    """The cells of a correlation matrix, keyed by (row label, column label)."""
    header, rows = tables[tag]
    cols = [key(h) for h in header[1:]]
    return {(key(r[0]), c): float(v) for r in rows for c, v in zip(cols, r[1:])}


def _require_currency(p: Params, ccy: str, place: str) -> None:
    """Stop as the VBA does when a parameter names a currency outside CURRENCIES (#532)."""
    if ccy not in p.currencies:
        raise ValueError(f"{place}: the currency {ccy} is not in CURRENCIES (P_General)")


def _read_currencies(p: Params, tables) -> None:
    """The codes of CURRENCIES on P_General, three letters each; the reporting currency is one of them."""
    for i, r in enumerate(tables["CURRENCIES"][1], 1):
        code = _text(r[0])
        if not re.fullmatch("[A-Z]{3}", code):
            raise ValueError(f"[CURRENCIES] data row {i} (P_General): the code '{code}' is not three letters")
        p.currencies.add(code)
    _require_currency(p, p.reporting_ccy, "[SETTINGS] (Control)")


def _require_currencies(p: Params, tables, sheet: str, specs) -> None:
    """Every currency of the first columns of each (tag, columns) table, a pair AAA/BBB read as two."""
    for tag, columns in specs:
        for i, r in enumerate(tables[tag][1], 1):
            for cell in r[:columns]:
                for ccy in _text(cell).split("/"):
                    _require_currency(p, ccy.strip(), f"[{tag}] data row {i} ({sheet})")


def _read_currency_map(p: Params, tables) -> None:
    """CURRENCY_MAP on P_General (#640), after CURRENCIES and COM_BUCKETS, with the stops of
    CORE_Params.LoadCurrencyMap in its order."""
    seen: set[str] = set()
    for i, r in enumerate(tables["CURRENCY_MAP"][1], 1):
        r = list(r) + [None] * (3 - len(r))
        place = f"[CURRENCY_MAP] data row {i} (P_General)"
        code, ccy, bucket = _text(r[0]), _text(r[1]), _label(r[2])
        if code in seen:
            raise ValueError(f"{place}: the code {code} repeats")
        if ccy and bucket:
            raise ValueError(f"{place}: the code {code} has both a regulatory currency and a commodity bucket")
        if not ccy and not bucket:
            raise ValueError(f"{place}: the code {code} has neither a regulatory currency nor a commodity bucket")
        if ccy:
            _require_currency(p, ccy, place)
            p.currency_map[code] = ccy
        if bucket:
            if bucket not in p.com_buckets:
                raise ValueError(f"{place}: the commodity bucket {bucket} is not in COM_BUCKETS (P_COM)")
            p.currency_map_com[code] = bucket
        seen.add(code)


def mapped_bucket(p: Params, rc: str, b: str) -> str | None:
    """The bucket a row is read in (#640): a GIRR or FX code of CURRENCY_MAP as its currency (CNH
    as CNY, CRR Article 325q(4)); None for a code the map gives to a commodity bucket, a precious
    metal (CRR Article 325as, Table 9), whose row is skipped."""
    if rc not in ("GIRR", "FX"):
        return b
    if b in p.currency_map_com:
        return None
    if not p.offshore_ccy_map:
        return b  # OFFSHORE_CCY_MAP off: the code is a currency of its own (#669)
    return p.currency_map.get(b, b)


def mapped_codes(p: Params, inputs: dict[str, Any]) -> dict[str, tuple[str, int, list[str], bool]]:
    """The INFO lines SBM-CCY-MAPPED of a run (#640): per code the map reads as a currency, in the
    order the rows name them, the currency, the rows that name it, their sheets and whether a GIRR
    row names it."""
    out: dict[str, list[Any]] = {}
    if not p.offshore_ccy_map:
        return {}
    for sheet, key in (("In_Delta", "delta"), ("In_Vega", "vega"), ("In_Curvature", "curvature")):
        for r in inputs.get(key, []):
            rc, b = _text(r[1]), _label(r[2])
            if rc not in ("GIRR", "FX") or b not in p.currency_map:
                continue
            entry = out.setdefault(b, [p.currency_map[b], 0, [], False])
            entry[1] += 1
            if sheet not in entry[2]:
                entry[2].append(sheet)
            entry[3] = entry[3] or rc == "GIRR"
    return {code: (ccy, rows, sheets, girr) for code, (ccy, rows, sheets, girr) in out.items()}


def params_from_workbook(wb) -> Params:
    p = Params()
    s = _kv(_tables(wb["Control"]), "SETTINGS")
    p.reporting_ccy = _text(s.get("REPORTING_CCY", "EUR"))
    p.girr_specified_on = _bool(s.get("GIRR_SPECIFIED_CCY_DISCRETION"))
    p.fx_specified_on = _bool(s.get("FX_SPECIFIED_PAIR_DISCRETION"))
    p.fx_curv_divisor_on = _bool(s.get("FX_CURVATURE_DIVISOR"))
    p.fx_curv_divisor_all_on = _bool(s.get("FX_CURVATURE_DIVISOR_ALL"))
    p.market_risk_multiplier = float(s["MARKET_RISK_MULTIPLIER"])
    # A workbook built before #669 has neither switch, and a blank value is the default
    p.com_spot_tenor = _text(s.get("COM_SPOT_TENOR")) or "CRR"
    if p.com_spot_tenor not in ("CRR", "MAR"):
        raise ValueError("[SETTINGS] (Control): COM_SPOT_TENOR must be CRR or MAR")
    p.offshore_ccy_map = _blank(s.get("OFFSHORE_CCY_MAP")) or _bool(s.get("OFFSHORE_CCY_MAP"))

    t = _tables(wb["P_General"])
    kv = _kv(t, "CORR_SCENARIOS")
    p.high_mult, p.low_mult = float(kv["HIGH_MULTIPLIER"]), float(kv["LOW_MULTIPLIER"])
    kv = _kv(t, "VEGA")
    p.vega_alpha = float(kv["ALPHA"])
    p.vega_weights = [(_text(r[0]), _label(r[1]), float(r[2])) for r in t["VEGA_RW"][1]]
    p.vertices = {k: [float(x) for x in str(v).split(",") if x.strip()] for k, v in _kv(t, "VERTICES").items()}
    p.sbm_multiplier = float(_kv(t, "AGGREGATION")["SBM_MULTIPLIER"])
    _read_currencies(p, t)

    t = _tables(wb["P_GIRR"])
    p.girr_rw = {float(r[0]): float(r[1]) for r in t["GIRR_RW"][1]}
    kv = _kv(t, "GIRR_PARAMS")
    p.girr_inflation_factor = _text(kv.pop("INFLATION_RISK_FACTOR", None))
    if p.girr_inflation_factor not in ("CURRENCY", "CURVE"):
        raise ValueError("INFLATION_RISK_FACTOR must be CURRENCY or CURVE")
    p.girr = {k: float(v) for k, v in kv.items()}
    p.girr_specified = {_text(r[0]) for r in t["GIRR_SPECIFIED_CCY"][1]}
    p.girr_xccy_bases = {_text(r[0]) for r in t["GIRR_XCCY_BASES"][1]}
    p.girr_gamma_pairs = {ccy_pair(_text(r[0]), _text(r[1])): float(r[2]) for r in t["GIRR_GAMMA_PAIRS"][1]}
    _require_currencies(p, t, "P_GIRR", (("GIRR_SPECIFIED_CCY", 1), ("GIRR_XCCY_BASES", 1), ("GIRR_GAMMA_PAIRS", 2)))

    t = _tables(wb["P_CSR"])
    for r in t["CSR_BUCKETS"][1]:
        p.csr_buckets[_label(r[0])] = {"rating": _text(r[2]), "group": _label(r[3]), "type": _text(r[4]), "rw": float(r[5])}
    p.csr = {k: float(v) for k, v in _kv(t, "CSR_PARAMS").items()}
    p.csr_sector = _matrix(t, "CSR_GAMMA_SECTOR", _label)
    p.csr_rating = _matrix(t, "CSR_GAMMA_RATING", _text)

    t = _tables(wb["P_CSR_SEC"])
    for r in t["CSR_SEC_NCTP_BUCKETS"][1]:
        p.csr_sec_buckets[_label(r[0])] = {"type": _text(r[3]), "rw": float(r[4])}
    kv = _kv(t, "CSR_SEC_NCTP_PARAMS")
    p.csr_sec_other_added = _bool(kv.pop("OTHER_ADDED"))
    p.csr_sec = {k: float(v) for k, v in kv.items()}
    for r in t["CSR_SEC_CTP_BUCKETS"][1]:
        p.csr_ctp_buckets[_label(r[0])] = {"rating": _text(r[2]), "group": _label(r[3]), "type": _text(r[4]), "rw": float(r[5])}
    p.csr_ctp = {k: float(v) for k, v in _kv(t, "CSR_SEC_CTP_PARAMS").items()}
    p.csr_ctp_rating = _matrix(t, "CSR_SEC_CTP_GAMMA_RATING", _text)

    t = _tables(wb["P_EQ"])
    for r in t["EQ_BUCKETS"][1]:
        p.eq_buckets[_label(r[0])] = {"type": _text(r[2]), "rw_spot": float(r[3]), "rw_repo": float(r[4]), "rho": float(r[5])}
    p.eq = {k: float(v) for k, v in _kv(t, "EQ_PARAMS").items()}
    p.eq_gamma = _matrix(t, "EQ_GAMMA", _label)

    t = _tables(wb["P_COM"])
    for r in t["COM_BUCKETS"][1]:
        p.com_buckets[_label(r[0])] = {"rw": float(r[2]), "rho": float(r[3]), "div": float(r[4])}
    p.com = {k: float(v) for k, v in _kv(t, "COM_PARAMS").items()}
    p.com_gamma = _matrix(t, "COM_GAMMA", _label)
    _read_currency_map(p, _tables(wb["P_General"]))

    t = _tables(wb["P_FX"])
    kv = _kv(t, "FX_PARAMS")
    p.fx_first_order_crosses = _bool(kv.pop("FIRST_ORDER_CROSSES"))
    p.fx = {k: float(v) for k, v in kv.items()}
    p.fx_pairs = {_text(r[0]) for r in t["FX_SPECIFIED_PAIRS"][1]}
    _require_currencies(p, t, "P_FX", (("FX_RW_PAIRS", 1), ("FX_SPECIFIED_PAIRS", 1)))
    for r in t["FX_RW_PAIRS"][1]:
        first, second = (c.strip() for c in _text(r[0]).split("/"))
        p.fx_rw_pairs[ccy_pair(first, second)] = (_text(r[1]), float(r[2]))

    t = _tables(wb["P_DRC"])
    p.drc_rw = {_text(r[0]): float(r[1]) for r in t["DRC_RW"][1]}
    p.drc_seniority = {_text(r[0]): (int(r[1]), float(r[2])) for r in t["DRC_SENIORITY"][1]}
    kv = _kv(t, "DRC_PARAMS")
    p.drc_equity_any_maturity = _bool(kv.pop("EQUITY_ANY_MATURITY"))
    p.drc = {k: float(v) for k, v in kv.items()}
    p.drc_buckets = [_text(r[0]) for r in t["DRC_BUCKETS"][1]]
    p.drc_sec = {k: float(v) for k, v in _kv(t, "DRC_SEC_PARAMS").items()}
    p.drc_sec_buckets = [_text(r[0]) for r in t["DRC_SEC_BUCKETS"][1]]

    t = _tables(wb["P_RRAO"])
    p.rrao_rw = {_text(r[0]): float(r[1]) for r in t["RRAO_RW"][1]}
    p.rrao_multiplier = {_text(r[0]): float(r[2]) for r in t["RRAO_RW"][1]}
    return p


def _cell_value(cell):
    """A cell's value, with a number formatted as TRUE/FALSE read as a Boolean.

    LibreOffice saves a Boolean cell as a number whose format shows TRUE or
    FALSE; the VBA reads such a cell as the flag it shows (CellBool, #144). A
    plain number keeps its value, so 1 or 0 is not a flag.
    """
    v = cell.value
    if isinstance(v, bool) or not isinstance(v, (int, float)):
        return v
    sections = [s.strip() for s in (cell.number_format or "").split(";")]
    if len(sections) < 2:
        return v
    shown = sections[0] if v > 0 else sections[1] if v < 0 else sections[2] if len(sections) > 2 else sections[0]
    shown = shown.strip('"').strip().upper()
    return {"TRUE": True, "FALSE": False}.get(shown, v)


def _input_rows(ws, ncols):
    out = []
    for cells in ws.iter_rows(min_row=FIRST_DATA_ROW, min_col=FIRST_COL + 1):
        r = [_cell_value(c) for c in cells] + [None] * ncols
        if r[0] in (None, "") and r[1] in (None, ""):
            break
        out.append(r[:ncols])
    return out


def inputs_from_workbook(wb) -> dict[str, list[list[Any]]]:
    return {
        "delta": _input_rows(wb["In_Delta"], 7),
        "vega": _input_rows(wb["In_Vega"], 8),
        "curvature": _input_rows(wb["In_Curvature"], 8),
        "drc": _input_rows(wb["In_DRC"], 9),
        "drc_sec": _input_rows(wb["In_DRC_SEC"], 11),
        "rrao": _input_rows(wb["In_RRAO"], 3),
    }


# ---------------------------------------------------------------------------
# Risk factors
# ---------------------------------------------------------------------------
@dataclass
class RF:
    rc: str
    bucket: str
    qual: str
    sub: str
    t1: float
    t2: float
    a1: float
    a2: float = 0.0
    rw: float = 0.0
    rw_key: str = ""  # CSR delta: the bucket or sub-bucket label of the risk weight


def _in(x, values):
    return any(abs(x - v) < EPS for v in values)


_CSR_LABEL = re.compile(r"([0-9]+)[A-Z]*")


def csr_bucket_of(label: str) -> str:
    """Bucket of a CSR label: a sub-bucket such as 10A belongs to bucket 10.

    CRR Article 325ah, Table 4, gives bucket 10 a risk weight per credit quality
    step; P_CSR lists it as the sub-buckets 10A and 10B, aggregated in bucket 10.
    """
    m = _CSR_LABEL.fullmatch(label)
    return str(int(m.group(1))) if m else label


def aggregation_bucket(rc: str, label: str) -> str:
    """The bucket a risk factor is aggregated in: a CSR sub-bucket's bucket, otherwise the label."""
    return csr_bucket_of(label) if rc == "CSR_NS" else label


def csr_sub_buckets(p: Params, b: str) -> list[str]:
    return [k for k in p.csr_buckets if k != b and csr_bucket_of(k) == b]


def csr_bucket(p: Params, b: str) -> CsrBucket:
    """The bucket row of a CSR bucket, or of its first sub-bucket."""
    return p.csr_buckets[b] if b in p.csr_buckets else p.csr_buckets[csr_sub_buckets(p, b)[0]]


def ccy_pair(a: str, b: str) -> tuple[str, str]:
    """The key of a currency pair, whatever the order of its two currencies."""
    return (a, b) if a <= b else (b, a)


def inflation_qualifier(p: Params, bucket: str, q: str) -> str:
    """Qualifier of a GIRR inflation risk factor: the currency for one risk factor
    per currency (CRR Article 325l(5)), the curve name for one per curve."""
    return bucket if p.girr_inflation_factor == "CURRENCY" else q


def xccy_base_admitted(p: Params, q: str) -> bool:
    """True when a cross-currency basis may be over the currency q: one of the
    admitted bases (CRR Article 325l(6): EUR and USD), or any when none is listed."""
    return not p.girr_xccy_bases or q in p.girr_xccy_bases


def com_tenor(p: Params, t: float) -> float:
    """Tenor of a commodity delta sensitivity: a tenor of 0 (spot) takes the vertex
    SPOT_VERTEX names, since CRR Article 325p(2) has no 0-year vertex; 0 keeps it. Under the
    MAR treatment of COM_SPOT_TENOR it stays at 0, the first vertex of MAR21.13 (#669)."""
    if p.com_spot_tenor == "MAR":
        return t
    spot = p.com.get("SPOT_VERTEX", 0.0)
    return spot if t == 0.0 and spot else t


def com_rho_tenor(p: Params, bucket: str) -> float:
    """Correlation between two tenors of a commodity bucket: RHO_TENOR (CRR Article
    325at(2)) divided by the divisor of the bucket (99.1% for EU ETS carbon trading)."""
    return p.com["RHO_TENOR"] / p.com_buckets[bucket]["div"]


def _bucket_valid(p: Params, rc, b) -> bool:
    if rc in ("GIRR", "FX"):
        return b in p.currencies and not (rc == "FX" and b == p.reporting_ccy)
    if rc == "CSR_NS":
        return b in p.csr_buckets or bool(csr_sub_buckets(p, b))
    if rc == "CSR_SEC_NCTP":
        return b in p.csr_sec_buckets
    if rc == "CSR_SEC_CTP":
        return b in p.csr_ctp_buckets
    tables: dict[str, Mapping[str, object]] = {"CSR_NS": p.csr_buckets, "EQ": p.eq_buckets, "COM": p.com_buckets}
    table = tables[rc]
    return b in table


def _net(rfs):
    out: OrderedDict[tuple[str, str, str, str, float, float, str], RF] = OrderedDict()
    for f in rfs:
        key = (f.rc, f.bucket, f.qual, f.sub, round(f.t1, 6), round(f.t2, 6), f.rw_key)
        if key in out:
            out[key].a1 += f.a1
            out[key].a2 += f.a2
        else:
            out[key] = f
    return list(out.values())


def delta_risk_factors(p: Params, rows):
    rfs = _net(_delta_rows(p, rows))
    for f in rfs:
        f.rw = delta_rw(p, f)
    return rfs


def _delta_rows(  # noqa: C901 -- follows the CRR steps in order, to be read against the regulation
    p: Params, rows
) -> list[RF]:
    """One risk factor per delta row the engine keeps, before netting; a rejected row has none."""
    rfs = []
    for r in rows:
        rc, b, q, sub = _text(r[1]), _label(r[2]), _text(r[3]), _text(r[4])
        rw_key = ""
        mapped = mapped_bucket(p, rc, b)
        if mapped is None:
            continue
        b = mapped
        t = _num(r[5]) if _is_num(r[5]) else 0.0
        if rc not in RISK_CLASSES or not _bucket_valid(p, rc, b) or not _is_num(r[6]):
            continue
        if not _blank_or_num(r[5]):
            continue
        if rc == "GIRR":
            sub = sub or "YIELD"
            if sub == "YIELD" and not _in(t, p.vertices["GIRR_TENORS"]):
                continue
            if sub in ("INFLATION", "XCCY"):
                t = 0.0
            if sub not in ("YIELD", "INFLATION", "XCCY"):
                continue
            if sub == "INFLATION":
                q = inflation_qualifier(p, b, q)
            if sub == "XCCY" and (not xccy_base_admitted(p, q) or q == b):
                continue  # a basis outside GIRR_XCCY_BASES, or over its own currency
        elif rc == "CSR_NS":
            sub = sub or "BOND"
            if sub not in ("BOND", "CDS") or not _in(t, p.vertices["CSR_TENORS"]):
                continue
            if b not in p.csr_buckets:
                continue  # bucket 10: the delta risk weight needs the sub-bucket (10A, 10B)
            rw_key, b = b, csr_bucket_of(b)
        elif rc in ("CSR_SEC_NCTP", "CSR_SEC_CTP"):
            # CRR Article 325n(5)(a): the tranche credit spread curve (non-ACTP); Article
            # 325n(3)(a): the curves of the issuers of the underlying exposures (ACTP); on the CSR vertices
            sub = sub or "BOND"
            if sub not in ("BOND", "CDS") or not _in(t, p.vertices["CSR_TENORS"]):
                continue
        elif rc == "EQ":
            sub = sub or "SPOT"
            if sub not in ("SPOT", "REPO"):
                continue
            t = 0.0
        elif rc == "COM":
            t = com_tenor(p, t)
            if not (_in(t, p.vertices["COM_TENORS"]) or (t == 0.0 and p.com_spot_tenor == "MAR")):
                continue
        elif rc == "FX":
            if sub:
                continue  # an FX risk factor has no sub-type
            q, sub, t = b, "", 0.0
        if not q:
            continue
        rfs.append(RF(rc, b, q, sub, t, 0.0, _num(r[6]), rw_key=rw_key))
    return rfs


def delta_rw(p: Params, f: RF) -> float:
    if f.rc == "GIRR":
        if f.sub == "INFLATION":
            rw = p.girr["RW_INFLATION"]
        elif f.sub == "XCCY":
            rw = p.girr["RW_XCCY"]
        else:
            rw = next(v for k, v in p.girr_rw.items() if abs(k - f.t1) < EPS)
        # CRR Article 325ae(3), points (a) and (b): the yield, inflation and
        # cross-currency basis weights.
        if p.girr_specified_on and (f.bucket in p.girr_specified or f.bucket == p.reporting_ccy):
            rw /= p.girr["SPECIFIED_DIVISOR"]
        return rw
    if f.rc == "CSR_NS":
        return p.csr_buckets[f.rw_key]["rw"]
    if f.rc == "CSR_SEC_NCTP":
        return p.csr_sec_buckets[f.bucket]["rw"]  # CRR Article 325am(1): the same for every tenor
    if f.rc == "CSR_SEC_CTP":
        return p.csr_ctp_buckets[f.bucket]["rw"]  # CRR Article 325ak: the same for every tenor
    if f.rc == "EQ":
        b = p.eq_buckets[f.bucket]
        return b["rw_repo"] if f.sub == "REPO" else b["rw_spot"]
    if f.rc == "COM":
        return p.com_buckets[f.bucket]["rw"]
    return fx_rw(p, f.bucket)


def fx_rw(p: Params, ccy: str) -> float:
    """FX delta risk weight of a currency against the reporting currency.

    A pair with a risk weight of its own takes it, as the weight (RW) or as a
    divisor of the general weight (DIVISOR), and is not divided again: the
    ERM II currencies against the euro and the permitted constant pegs (CRR
    Article 325av(2), (3) and (5)). Any other pair takes the general weight,
    divided for a most liquid pair when the switch is on (Article 325av(4)).
    """
    own = p.fx_rw_pairs.get(ccy_pair(ccy, p.reporting_ccy))
    if own is not None:
        method, value = own
        return value if method == "RW" else p.fx["RW"] / value
    rw = p.fx["RW"]
    if p.fx_specified_on and fx_pair_specified(p, ccy, p.reporting_ccy):
        rw /= p.fx["SPECIFIED_DIVISOR"]
    return rw


def fx_pair_specified(p: Params, a: str, b: str) -> bool:
    """Listed pair (CRR Article 325av(4)); with first-order crosses on, also a
    cross of two currencies each listed against USD (MAR21.88)."""
    if {f"{a}/{b}", f"{b}/{a}"} & p.fx_pairs:
        return True
    if not p.fx_first_order_crosses:
        return False
    usd_paired = {"USD"} | {x.split("/")[1] for x in p.fx_pairs if x.startswith("USD/")} | {
        x.split("/")[0] for x in p.fx_pairs if x.endswith("/USD")
    }
    return a in usd_paired and b in usd_paired


def vega_rw(p: Params, rc, bucket) -> float:
    """The vega risk weight of the bucket's own row, else of the row of the risk class for
    every other bucket (CRR Article 325ax(2), Table 1)."""
    rw = next((v for c, b, v in p.vega_weights if c == rc and b == bucket), None)
    if rw is None:
        rw = next(v for c, b, v in p.vega_weights if c == rc and b == "*")
    return rw


def _same_name_sub_type(rc: str, sub: str) -> bool:
    """Vega and curvature sub-types outside GIRR. CSR may name the bond or CDS
    curve and equity the spot price, both one risk factor per name; equity repo
    rates have no vega or curvature (CRR Article 325o(3) and (4)), FX has no sub-type, and a
    commodity's sub-type is its delivery location (free text)."""
    allowed = {"CSR_NS": ("", "BOND", "CDS"), "CSR_SEC_NCTP": ("", "BOND", "CDS"), "CSR_SEC_CTP": ("", "BOND", "CDS"),
               "EQ": ("", "SPOT"), "FX": ("",)}
    return rc not in allowed or sub in allowed[rc]


def _girr_vega_factor(p: Params, r, b: str, q: str, sub: str, tund: float) -> tuple[str, str, float] | None:
    """Qualifier, sub-type and underlying maturity of a GIRR vega risk factor;
    None when the row is rejected."""
    sub = sub or "YIELD"
    if sub == "YIELD":
        # one vega surface per currency: option x underlying maturity
        return ("", sub, tund) if _in(tund, p.vertices["VEGA_MATURITIES"]) else None
    if sub not in ("INFLATION", "XCCY"):
        return None
    # option maturity only (MAR21.8 FAQ4): an underlying maturity is an input error
    if not (r[6] is None or (isinstance(r[6], str) and r[6].strip() == "")):
        return None
    # the qualifier of the delta risk factor
    if sub == "INFLATION":
        return inflation_qualifier(p, b, q), sub, 0.0
    return (q, sub, 0.0) if xccy_base_admitted(p, q) and q != b else None


def vega_risk_factors(p: Params, rows):
    rfs = _net(_vega_rows(p, rows))
    for f in rfs:
        f.rw = vega_rw(p, f.rc, f.bucket)
    return rfs


def _vega_rows(p: Params, rows) -> list[RF]:
    """One risk factor per vega row the engine keeps, before netting; a rejected row has none."""
    rfs = []
    mats = p.vertices["VEGA_MATURITIES"]
    for r in rows:
        rc, b, q, sub = _text(r[1]), _label(r[2]), _text(r[3]), _text(r[4])
        mapped = mapped_bucket(p, rc, b)
        if mapped is None:
            continue
        b = mapped
        if not (_blank_or_num(r[5]) and _blank_or_num(r[6])):
            continue
        topt, tund = _num(r[5]), _num(r[6])
        if rc not in RISK_CLASSES or not _bucket_valid(p, rc, b) or not _is_num(r[7]):
            continue
        b = aggregation_bucket(rc, b)
        if not _in(topt, mats):
            continue
        if rc == "GIRR":
            factor = _girr_vega_factor(p, r, b, q, sub, tund)
            if factor is None:
                continue
            q, sub, tund = factor
        else:
            tund = 0.0
            if not _same_name_sub_type(rc, sub):
                continue
            if rc in ("CSR_NS", "CSR_SEC_NCTP", "CSR_SEC_CTP", "EQ", "COM"):
                sub = ""  # vega risk factors: name, tranche or commodity, and option maturity only
            elif rc == "FX":
                q, sub = b, ""
            if not q:
                continue
        rfs.append(RF(rc, b, q, sub, topt, tund, _num(r[7])))
    return rfs


def curvature_risk_factors(p: Params, rows):
    return _net(_curvature_rows(p, rows))


def _curvature_rows(p: Params, rows) -> list[RF]:
    """One risk factor per curvature row the engine keeps, before netting; a rejected row has none."""
    rfs = []
    for r in rows:
        r = list(r) + [None] * (8 - len(r))
        rc, b, q, sub = _text(r[1]), _label(r[2]), _text(r[3]), _text(r[4])
        mapped = mapped_bucket(p, rc, b)
        if mapped is None:
            continue
        b = mapped
        if rc not in RISK_CLASSES or not _bucket_valid(p, rc, b) or not (_is_num(r[5]) and _is_num(r[6])):
            continue
        b = aggregation_bucket(rc, b)
        ref_ccy = _flag(r[7])
        if ref_ccy is None:
            continue
        up, dn = _num(r[5]), _num(r[6])
        # CRR Article 325q(5): options not referencing the reporting currency may be divided
        # by 1.5; Article 325q(6): every FX instrument only with supervisory approval (_ALL)
        divided = p.fx_curv_divisor_all_on or (p.fx_curv_divisor_on and not ref_ccy)
        div = p.fx["CURVATURE_DIVISOR"] if divided else 1.0
        if rc == "GIRR":
            if sub not in ("", "YIELD"):
                continue  # CRR Article 325l(9): no curvature for inflation or cross-currency basis
            q, sub = "", ""
        elif not _same_name_sub_type(rc, sub):
            continue
        elif rc in ("CSR_NS", "CSR_SEC_NCTP", "CSR_SEC_CTP", "EQ", "COM"):
            sub = ""  # one curvature risk factor per issuer, tranche or commodity
        elif rc == "FX":
            q, sub = b, ""
            up, dn = up / div, dn / div
        if rc != "GIRR" and not q:
            continue
        rfs.append(RF(rc, b, q, sub, 0.0, 0.0, up, dn))
    return rfs


# ---------------------------------------------------------------------------
# Correlations
# ---------------------------------------------------------------------------
def scenario(rho, scen, p: Params):
    rho = np.asarray(rho, dtype=float)
    if scen == "HIGH":
        return np.minimum(p.high_mult * rho, 1.0)
    if scen == "LOW":
        return np.maximum(2.0 * rho - 1.0, p.low_mult * rho)
    return rho


def _issuer_rho(p: Params, rc, bucket, a: RF, b: RF) -> float:
    """Underlying correlation without the tenor component."""
    if rc == "CSR_NS":
        name = 1.0 if a.qual == b.qual else (p.csr["RHO_NAME_INDEX"] if csr_bucket(p, bucket)["type"] == "INDEX" else p.csr["RHO_NAME"])
        return name * (1.0 if a.sub == b.sub else p.csr["RHO_BASIS"])
    if rc == "EQ":
        return 1.0 if a.qual == b.qual else p.eq_buckets[bucket]["rho"]
    if rc == "COM":
        cty = 1.0 if a.qual == b.qual else p.com_buckets[bucket]["rho"]
        return cty * (1.0 if a.sub == b.sub else p.com["RHO_BASIS"])
    return 1.0


def delta_rho(p: Params, rc, bucket, a: RF, b: RF) -> float:
    if rc == "GIRR":
        g = p.girr
        if "XCCY" in (a.sub, b.sub):
            return g["RHO_XCCY"]
        if a.sub == b.sub == "INFLATION":
            return g["RHO_DIFF_CURVE"]
        if "INFLATION" in (a.sub, b.sub):
            return g["RHO_INFLATION"]
        if abs(a.t1 - b.t1) < EPS:
            rho = 1.0
        else:
            rho = max(math.exp(-g["THETA"] * abs(a.t1 - b.t1) / min(a.t1, b.t1)), g["RHO_FLOOR"])
        return rho * (1.0 if a.qual == b.qual else g["RHO_DIFF_CURVE"])
    if rc == "CSR_NS":
        return _issuer_rho(p, rc, bucket, a, b) * (1.0 if abs(a.t1 - b.t1) < EPS else p.csr["RHO_TENOR"])
    if rc == "CSR_SEC_NCTP":
        # CRR Article 325an(1): tranche x tenor x basis; the qualifier is the tranche
        s = p.csr_sec
        return ((1.0 if a.qual == b.qual else s["RHO_TRANCHE"])
                * (1.0 if abs(a.t1 - b.t1) < EPS else s["RHO_TENOR"])
                * (1.0 if a.sub == b.sub else s["RHO_BASIS"]))
    if rc == "CSR_SEC_CTP":
        # CRR Article 325al(1): Article 325ai with its own basis correlation; the qualifier is the issuer
        s = p.csr_ctp
        return ((1.0 if a.qual == b.qual else s["RHO_NAME"])
                * (1.0 if abs(a.t1 - b.t1) < EPS else s["RHO_TENOR"])
                * (1.0 if a.sub == b.sub else s["RHO_BASIS"]))
    if rc == "EQ":
        return _issuer_rho(p, rc, bucket, a, b) * (1.0 if a.sub == b.sub else p.eq["RHO_SPOT_REPO"])
    if rc == "COM":
        return _issuer_rho(p, rc, bucket, a, b) * (1.0 if abs(a.t1 - b.t1) < EPS else com_rho_tenor(p, bucket))
    return 1.0


def _mat_rho(p: Params, x, y) -> float:
    return 1.0 if abs(x - y) < EPS else math.exp(-p.vega_alpha * abs(x - y) / min(x, y))


def _name_rho(p: Params, rc, bucket, a: RF, b: RF) -> float:
    """Delta correlation on the dimension vega/curvature share with delta: name or commodity."""
    if a.qual == b.qual:
        return 1.0
    if rc == "CSR_NS":
        return p.csr["RHO_NAME_INDEX"] if csr_bucket(p, bucket)["type"] == "INDEX" else p.csr["RHO_NAME"]
    if rc == "CSR_SEC_NCTP":
        return p.csr_sec["RHO_TRANCHE"]
    if rc == "CSR_SEC_CTP":
        return p.csr_ctp["RHO_NAME"]
    if rc == "EQ":
        return p.eq_buckets[bucket]["rho"]
    if rc == "COM":
        return p.com_buckets[bucket]["rho"]
    return 1.0


def _girr_vega_rho(p: Params, a: RF, b: RF) -> float:
    """Correlation of the underlyings of two GIRR vega risk factors: the
    underlying maturity correlation of CRR Article 325ay(1) for two yield
    surfaces, otherwise the sub-type and curve correlations of Article 325af
    (inflation and cross-currency basis: MAR21.8 FAQ4, decision O2)."""
    g = p.girr
    if a.sub == b.sub == "YIELD":
        return _mat_rho(p, a.t2, b.t2)
    if a.sub == b.sub and a.qual == b.qual:
        return 1.0
    if "XCCY" in (a.sub, b.sub):
        return g["RHO_XCCY"]
    if a.sub == b.sub == "INFLATION":
        return g["RHO_DIFF_CURVE"]
    return g["RHO_INFLATION"]


def vega_rho(p: Params, rc, bucket, a: RF, b: RF) -> float:
    und = _girr_vega_rho(p, a, b) if rc == "GIRR" else _name_rho(p, rc, bucket, a, b)
    return min(_mat_rho(p, a.t1, b.t1) * und, 1.0)


def curvature_rho(p: Params, rc, bucket, a: RF, b: RF) -> float:
    return _name_rho(p, rc, bucket, a, b) ** 2


def gamma(p: Params, rc, b, c) -> float:
    if rc == "GIRR":
        # a pair with a gamma of its own: the euro and an ERM II currency (CRR Article 325ag(2))
        return p.girr_gamma_pairs.get(ccy_pair(b, c), p.girr["GAMMA"])
    if rc == "FX":
        return p.fx["GAMMA"]
    if rc == "CSR_SEC_NCTP":
        return p.csr_sec["GAMMA"]  # CRR Article 325ao(1)
    if rc == "CSR_SEC_CTP":
        # CRR Article 325al(2), which takes Article 325aj: rating factor times sector correlation
        bb, cc = p.csr_ctp_buckets[b], p.csr_ctp_buckets[c]
        return p.csr_ctp_rating[(bb["rating"], cc["rating"])] * p.csr_sector[(bb["group"], cc["group"])]
    if rc == "CSR_NS":
        bb, cc = csr_bucket(p, b), csr_bucket(p, c)
        return p.csr_rating[(bb["rating"], cc["rating"])] * p.csr_sector[(bb["group"], cc["group"])]
    if rc == "EQ":
        return p.eq_gamma[(b, c)]
    return p.com_gamma[(b, c)]


def is_other(p: Params, rc, b) -> bool:
    if rc == "CSR_NS":
        return csr_bucket(p, b)["type"] == "OTHER"
    if rc == "CSR_SEC_NCTP":
        return p.csr_sec_buckets[b]["type"] == "OTHER"
    if rc == "CSR_SEC_CTP":
        return p.csr_ctp_buckets[b]["type"] == "OTHER"
    if rc == "EQ":
        return p.eq_buckets[b]["type"] == "OTHER"
    return False


def is_added(p: Params, rc, b) -> bool:
    """A bucket whose requirement is added to the risk class requirement outside the square
    root, with no diversification or hedging: bucket 25 of non-ACTP securitizations (CRR
    Article 325ao(2)), when OTHER_ADDED is TRUE."""
    return rc == "CSR_SEC_NCTP" and p.csr_sec_other_added and is_other(p, rc, b)


def _bucket_sort_key(b):
    """Numbered buckets by value, a number followed by letters right after its number
    (3, 3A, 3B, 4), other labels by text."""
    m = re.match(r"[0-9]+", b)
    return (0, int(m.group()), b) if m else (1, 0, b)


# ---------------------------------------------------------------------------
# SBM aggregation
# ---------------------------------------------------------------------------
def _psi_matrix(x):
    neg = x < 0
    return np.where(np.outer(neg, neg), 0.0, 1.0)


def sbm_component(  # noqa: C901 -- follows the CRR steps in order, to be read against the regulation
    p: Params, comp, rfs
):
    """Return (capital[rc][scen], alt[rc][scen], buckets[(rc, scen, bucket)] = (Kb, Sb, n, note))."""
    rho_fn = {"DELTA": delta_rho, "VEGA": vega_rho, "CURVATURE": curvature_rho}[comp]
    capital = {rc: {s: 0.0 for s in SCENARIOS} for rc in RISK_CLASSES}
    alt_used = {rc: {s: False for s in SCENARIOS} for rc in RISK_CLASSES}
    bucket_out = {}
    for rc in RISK_CLASSES:
        groups = defaultdict(list)
        for f in rfs:
            if f.rc == rc:
                groups[f.bucket].append(f)
        labels = sorted(groups, key=_bucket_sort_key)
        if not labels:
            continue
        base_rho = {}
        for b in labels:
            fs = groups[b]
            n = len(fs)
            m = np.eye(n)
            for i in range(n):
                for j in range(n):
                    if i != j:
                        m[i, j] = rho_fn(p, rc, b, fs[i], fs[j])
            base_rho[b] = m
        other = np.array([is_other(p, rc, b) for b in labels])
        added = np.array([is_added(p, rc, b) for b in labels])
        inside = ~added
        # Every bucket, the "other" ones included, is inside the square root of CRR Article 325f(8);
        # gamma is 0% between an "other" bucket and any other bucket (Articles 325aj and 325ar(b)).
        # Only an added bucket stays out of it (Article 325ao(2)).
        base_gamma = np.array([
            [1.0 if b == c else gamma(p, rc, b, c) for c in labels]
            for b in labels
        ])
        if comp == "CURVATURE":
            base_gamma = base_gamma ** 2

        for s in SCENARIOS:
            K = np.zeros(len(labels))
            S = np.zeros(len(labels))
            notes = []
            for k, b in enumerate(labels):
                fs = groups[b]
                rho = scenario(base_rho[b], s, p)
                np.fill_diagonal(rho, 1.0)
                note = ""
                if comp == "CURVATURE":
                    up = np.array([f.a1 for f in fs])
                    dn = np.array([f.a2 for f in fs])
                    if other[k]:
                        kup, kdn = np.maximum(up, 0).sum(), np.maximum(dn, 0).sum()
                    else:
                        def kcurv(x):
                            off = rho * np.outer(x, x) * _psi_matrix(x)
                            np.fill_diagonal(off, 0.0)
                            return math.sqrt(max((np.maximum(x, 0) ** 2).sum() + off.sum(), 0.0))
                        kup, kdn = kcurv(up), kcurv(dn)
                    if math.isclose(kup, kdn, rel_tol=1e-7, abs_tol=1e-7):
                        pick_up = up.sum() > dn.sum()
                    else:
                        pick_up = kup > kdn
                    K[k], S[k] = (kup, up.sum()) if pick_up else (kdn, dn.sum())
                    note = "UP" if pick_up else "DOWN"
                else:
                    ws = np.array([f.rw * f.a1 for f in fs])
                    S[k] = ws.sum()
                    K[k] = np.abs(ws).sum() if other[k] else math.sqrt(max(ws @ rho @ ws, 0.0))
                if other[k]:
                    note = (note + ";OTHER") if note else "OTHER"
                if added[k]:
                    note += ";ADDED"
                notes.append(note)

            g = scenario(base_gamma, s, p)
            np.fill_diagonal(g, 0.0)

            # An added bucket is outside the aggregation: its K is summed after the square root
            def across(Sv):
                Ki, Si, gi = K[inside], Sv[inside], g[np.ix_(inside, inside)]
                cross = gi * np.outer(Si, Si)
                if comp == "CURVATURE":
                    cross = cross * _psi_matrix(Si)
                return (Ki ** 2).sum() + cross.sum()

            total_sq = across(S)
            alt = False
            S_report = S.copy()
            if total_sq < 0 and comp != "CURVATURE":
                alt = True
                S_report = np.where(inside, np.clip(S, -K, K), S)
                total_sq = across(S_report)
            capital[rc][s] = math.sqrt(max(total_sq, 0.0)) + K[added].sum()
            alt_used[rc][s] = alt
            for k, b in enumerate(labels):
                note = notes[k]
                if alt and inside[k]:
                    note = (note + ";ALT_SB") if note else "ALT_SB"
                bucket_out[(rc, s, b)] = (K[k], S_report[k], len(groups[b]), note)
    return capital, alt_used, bucket_out


# ---------------------------------------------------------------------------
# DRC and RRAO
# ---------------------------------------------------------------------------
def _drc_positions(p: Params, rows) -> list[tuple[str, str, str, int, float]]:
    """The positions of the DRC rows the engine keeps: (obligor, bucket, quality, rank, jtd)."""
    positions = []
    for r in rows:
        obl, bucket, quality, sen = _text(r[1]), _text(r[2]), _text(r[3]), _text(r[4])
        if not obl or bucket not in p.drc_buckets or sen not in p.drc_seniority or quality not in p.drc_rw:
            continue
        if not (_is_num(r[5]) and _is_num(r[6])) or not (_blank_or_num(r[7]) and _blank_or_num(r[8])):
            continue
        notional, mv = _num(r[5]), _num(r[6])
        maturity = _num(r[7], p.drc["MAX_MATURITY"])
        # CRR Article 325x(4): cash equity is three months or at least one year, unless the
        # parameter lets it take any maturity (Delegated Regulation (EU) 2026/1221, Article 495q(a)).
        allowed = abs(maturity - p.drc["MIN_MATURITY"]) < 1e-6 or maturity >= p.drc["MAX_MATURITY"]
        if sen == "EQUITY" and not (allowed or p.drc_equity_any_maturity):
            continue
        lgd = _num(r[8]) if _is_num(r[8]) else p.drc_seniority[sen][1]
        jtd = lgd * notional + (mv - notional)
        jtd = max(jtd, 0.0) if notional >= 0 else min(jtd, 0.0)
        w = min(max(maturity, p.drc["MIN_MATURITY"]), p.drc["MAX_MATURITY"]) / p.drc["MAX_MATURITY"]
        positions.append((obl, bucket, quality, p.drc_seniority[sen][0], jtd * w))
    return positions


def _drc_split_obligors(positions) -> set[str]:
    """The obligors with positions in several buckets (CRR Article 325y(3))."""
    buckets: dict[str, set[str]] = {}
    for obl, bucket, *_ in positions:
        buckets.setdefault(obl, set()).add(bucket)
    return {obl for obl, names in buckets.items() if len(names) > 1}


def drc(p: Params, rows):
    """Return (total, obligors{name: (bucket, quality, rw, long, short)}, buckets{b: (...)})."""
    positions = _drc_positions(p, rows)
    obligors: OrderedDict[str, dict[str, Any]] = OrderedDict()
    for obl, bucket, quality, rank, jtd in positions:
        o = obligors.setdefault(obl, {"buckets": set(), "quality": quality, "pos": []})
        o["buckets"].add(bucket)
        # A reading of CRR Article 325y(1) (#142): the worst quality (highest risk weight); the
        # first one on a tie
        if p.drc_rw[quality] > p.drc_rw[o["quality"]]:
            o["quality"] = quality
        o["pos"].append((rank, jtd))
    # CRR Article 325y(3): an obligor belongs to one bucket; a split obligor is an input error
    obligors = OrderedDict((k, v) for k, v in obligors.items() if len(v["buckets"]) == 1)
    for o in obligors.values():
        o["bucket"] = next(iter(o["buckets"]))

    max_rank = max(v[0] for v in p.drc_seniority.values())
    result = OrderedDict()
    for name, o in obligors.items():
        longs = [0.0] * (max_rank + 1)
        shorts = [0.0] * (max_rank + 1)
        for rank, jtd in o["pos"]:
            if jtd >= 0:
                longs[rank] += jtd
            else:
                shorts[rank] -= jtd
        # Shorts can only hedge longs of equal or higher seniority rank.
        remaining_long = 0.0
        pool = 0.0
        for rank in range(1, max_rank + 1):
            pool += shorts[rank]
            used = min(longs[rank], pool)
            remaining_long += longs[rank] - used
            pool -= used
        rw = p.drc_rw[o["quality"]]
        result[name] = (o["bucket"], o["quality"], rw, remaining_long, pool)

    buckets = OrderedDict()
    total = 0.0
    for b in p.drc_buckets:
        members = [v for v in result.values() if v[0] == b]
        lg = sum(v[3] for v in members)
        sh = sum(v[4] for v in members)
        hbr = lg / (lg + sh) if lg + sh > 0 else 0.0
        wl = sum(v[2] * v[3] for v in members)
        wsh = sum(v[2] * v[4] for v in members)
        charge = max(wl - hbr * wsh, 0.0)
        buckets[b] = (lg, sh, hbr, wl, wsh, charge)
        total += charge
    return total, result, buckets


def rrao(p: Params, rows, multipliers: bool = True) -> float:
    """Gross notional times the risk weight and the multiplier of each row's category (CRR
    Article 325u(3); Delegated Regulation (EU) 2026/1221, Article 495p). With multipliers
    False, the requirement before the multipliers."""
    total = 0.0
    for r in rows:
        cat = _text(r[1])
        if _rrao_row_valid(p, r):
            total += p.rrao_rw[cat] * _num(r[2]) * (p.rrao_multiplier[cat] if multipliers else 1.0)
    return total


def _rrao_row_valid(p: Params, r) -> bool:
    """True when the engine keeps the RRAO row: a known category and a gross notional of zero or more."""
    return _text(r[1]) in p.rrao_rw and _is_num(r[2]) and _num(r[2]) >= 0


def rejected_rows(p: Params, inputs: dict[str, Any]) -> int:
    """The number of input rows the engine leaves out of the run (#640): the rows each loader
    rejects, and the positions of an obligor or a securitization group split across buckets."""
    count = len(inputs["delta"]) - len(_delta_rows(p, inputs["delta"]))
    count += len(inputs["vega"]) - len(_vega_rows(p, inputs["vega"]))
    count += len(inputs["curvature"]) - len(_curvature_rows(p, inputs["curvature"]))
    positions = _drc_positions(p, inputs["drc"])
    split = _drc_split_obligors(positions)
    count += len(inputs["drc"]) - len(positions) + sum(1 for position in positions if position[0] in split)
    sec_rows = inputs.get("drc_sec", [])
    sec_positions = _drc_sec_positions(p, sec_rows)
    sec_split = _drc_sec_split_groups(sec_positions)
    count += len(sec_rows) - len(sec_positions) + sum(1 for position in sec_positions if position[0] in sec_split)
    count += sum(1 for r in inputs["rrao"] if not _rrao_row_valid(p, r))
    return count


# ---------------------------------------------------------------------------
# Full run
# ---------------------------------------------------------------------------
def _drc_sec_positions(p: Params, rows) -> list[tuple[tuple[str, str, str, str], str, float, float, float, bool]]:
    """The positions of the securitization rows the engine keeps: (group, bucket, weight, jtd,
    market value, cash)."""
    positions = []
    for r in rows:
        portfolio, pool, tranche, bucket = _text(r[1]), _text(r[2]), _text(r[3]), _text(r[4])
        product = _text(r[5]) or "TRANCHED"
        quality, cash = _text(r[7]), (_text(r[10]) or "N")
        if portfolio not in ("NCTP", "CTP") or not pool:
            continue
        if product not in ("TRANCHED", "NON_TRANCHED") or (portfolio == "NCTP" and product != "TRANCHED"):
            continue
        if product == "TRANCHED" and not tranche:
            continue
        # Article 325aa(4): the buckets outside the ACTP; Article 325ad(2): a bucket per index
        if (portfolio == "NCTP" and bucket not in p.drc_sec_buckets) or not bucket:
            continue
        if cash not in ("Y", "N") or not _is_num(r[8]) or not _blank_or_num(r[9]):
            continue
        if product == "TRANCHED":
            if not _is_num(r[6]) or _num(r[6]) < 0:
                continue
            weight = p.drc_sec["RW_FACTOR"] * _num(r[6])
        else:
            if quality not in p.drc_rw:
                continue
            weight = p.drc_rw[quality]
        mv = _num(r[8])
        maturity = _num(r[9], p.drc["MAX_MATURITY"])
        # Article 325x(2) and (3), which Articles 325z(5) and 325ac(4)(a) apply with the maturity
        # of the tranche
        w = min(max(maturity, p.drc["MIN_MATURITY"]), p.drc["MAX_MATURITY"]) / p.drc["MAX_MATURITY"]
        positions.append(((portfolio, pool, tranche, product), bucket, weight, mv * w, mv, cash == "Y"))
    return positions


def _drc_sec_split_groups(positions) -> set[tuple[str, str, str, str]]:
    """The groups with positions in several buckets, an input error as a split obligor."""
    buckets: dict[tuple[str, str, str, str], set[str]] = {}
    for key, bucket, *_ in positions:
        buckets.setdefault(key, set()).add(bucket)
    return {key for key, names in buckets.items() if len(names) > 1}


def drc_sec(p: Params, rows):
    """The default risk charge for securitizations (CRR Articles 325z to 325ad).

    Returns {"NCTP": total, "CTP": total, "groups": {key: (...)}, "buckets": {(portfolio, b): (...)}}.
    A row is (ID, portfolio, pool, tranche, bucket, product, risk weight, credit quality, market
    value, maturity, cash). A group is a portfolio, pool, tranche and product: the exposures that
    net (Articles 325z(2) and 325ac(4)).
    """
    positions = _drc_sec_positions(p, rows)

    groups: OrderedDict[tuple[str, str, str, str], dict[str, Any]] = OrderedDict()
    for key, bucket, weight, jtd, mv, is_cash in positions:
        g = groups.setdefault(key, {"buckets": set(), "weight": weight, "jtd": 0.0, "mv": 0.0, "cash": True})
        g["buckets"].add(bucket)
        # The highest weight when the rows of a group differ, as the worst quality of an obligor
        g["weight"] = max(g["weight"], weight)
        g["jtd"] += jtd
        g["mv"] += mv
        g["cash"] = g["cash"] and is_cash
    # A group in several buckets is an input error, as an obligor split across buckets
    groups = OrderedDict((k, v) for k, v in groups.items() if len(v["buckets"]) == 1)

    result = OrderedDict()
    for key, g in groups.items():
        long, short = max(g["jtd"], 0.0), max(-g["jtd"], 0.0)
        weighted = g["weight"] * (long + short)
        # Article 325aa(3), outside the ACTP: a cash exposure is capped at its fair value, the market
        # value of the group; Article 325ad(1)(b) takes only the weight of Article 325aa(1)
        capped = key[0] == "NCTP" and g["cash"] and weighted > abs(g["mv"])
        if capped:
            weighted = abs(g["mv"])
        result[key] = (next(iter(g["buckets"])), g["weight"], long, short,
                       weighted if long > 0 else 0.0, weighted if short > 0 else 0.0, capped)

    def bucket_rows(portfolio, names, wts):
        rows_out = OrderedDict()
        for b in names:
            members = [v for k, v in result.items() if k[0] == portfolio and v[0] == b]
            lg, sh = sum(v[2] for v in members), sum(v[3] for v in members)
            wl, wsh = sum(v[4] for v in members), sum(v[5] for v in members)
            ratio = wts if wts is not None else (lg / (lg + sh) if lg + sh > 0 else 0.0)
            charge = wl - ratio * wsh
            rows_out[(portfolio, b)] = (lg, sh, ratio, wl, wsh, charge if wts is not None else max(charge, 0.0))
        return rows_out

    # The buckets of NCTP groups, in the order of DRC_SEC_BUCKETS
    used = {v[0] for k, v in result.items() if k[0] == "NCTP"}
    buckets = bucket_rows("NCTP", [b for b in p.drc_sec_buckets if b in used], None)
    nctp = sum(v[5] for v in buckets.values())
    # Article 325ad(3): one ratio over the whole ACTP; (2): a bucket per index, in order of appearance
    ctp_names = list(OrderedDict.fromkeys(v[0] for k, v in result.items() if k[0] == "CTP"))
    lg = sum(v[2] for k, v in result.items() if k[0] == "CTP")
    sh = sum(v[3] for k, v in result.items() if k[0] == "CTP")
    wts = lg / (lg + sh) if lg + sh > 0 else 0.0
    ctp_buckets = bucket_rows("CTP", ctp_names, wts)
    buckets.update(ctp_buckets)
    # Article 325ad(4)
    neg = p.drc_sec["ACTP_NEGATIVE_FACTOR"]
    ctp = max(sum(max(v[5], 0.0) + neg * min(v[5], 0.0) for v in ctp_buckets.values()), 0.0)
    return {"NCTP": nctp, "CTP": ctp, "groups": result, "buckets": buckets}


def run(p: Params, inputs: dict[str, Any]) -> dict[str, Any]:
    loaders = {
        "DELTA": delta_risk_factors(p, inputs["delta"]),
        "VEGA": vega_risk_factors(p, inputs["vega"]),
        "CURVATURE": curvature_risk_factors(p, inputs["curvature"]),
    }
    capital, alt, buckets = {}, {}, {}
    for comp, rfs in loaders.items():
        c, a, b = sbm_component(p, comp, rfs)
        for rc in RISK_CLASSES:
            for s in SCENARIOS:
                capital[(rc, comp, s)] = c[rc][s]
                alt[(rc, comp, s)] = a[rc][s]
        for (rc, s, bk), v in b.items():
            buckets[(rc, comp, s, bk)] = v
    sbm_by_scen = {s: sum(capital[(rc, comp, s)] for rc in RISK_CLASSES for comp in COMPONENTS) for s in SCENARIOS}
    best = "LOW"
    for s in SCENARIOS:
        if sbm_by_scen[s] > sbm_by_scen[best]:
            best = s
    drc_total, drc_obl, drc_buckets = drc(p, inputs["drc"])
    sec = drc_sec(p, inputs.get("drc_sec", []))
    # Article 325ab(1): no diversification between the three default risk charges
    drc_all = drc_total + sec["NCTP"] + sec["CTP"]
    rrao_total = rrao(p, inputs["rrao"])
    # Article 495s(1): the multiplier applies to the result of Article 325h(4), the largest
    # scenario total; Article 495v: the optional multiplier applies to the sum of Article 325c(2)
    sbm_after = sbm_by_scen[best] * p.sbm_multiplier
    total_before = sbm_after + drc_all + rrao_total
    summary = {
        "SBM_LOW": sbm_by_scen["LOW"],
        "SBM_MEDIUM": sbm_by_scen["MEDIUM"],
        "SBM_HIGH": sbm_by_scen["HIGH"],
        "SBM_SCENARIO": best,
        "SBM": sbm_by_scen[best],
        "SBM_AFTER_MULTIPLIER": sbm_after,
        "DRC_NONSEC": drc_total,
        "DRC_SEC_NCTP": sec["NCTP"],
        "DRC_SEC_CTP": sec["CTP"],
        "DRC": drc_all,
        "RRAO_BEFORE_MULTIPLIER": rrao(p, inputs["rrao"], multipliers=False),
        "RRAO": rrao_total,
        "TOTAL_BEFORE_MULTIPLIER": total_before,
        "TOTAL": total_before * p.market_risk_multiplier,
    }
    rejected = rejected_rows(p, inputs)
    return {
        "capital": capital,
        "alt": alt,
        "buckets": buckets,
        "summary": summary,
        # Out_Summary marks the results incomplete when a row was left out (#640)
        "completeness": {"RESULT_STATUS": "INCOMPLETE" if rejected else "COMPLETE", "REJECTED_ROWS": rejected},
        "drc_obligors": drc_obl,
        "drc_buckets": drc_buckets,
        "drc_sec_groups": sec["groups"],
        "drc_sec_buckets": sec["buckets"],
    }


# --------------------------------------------------------------------------
# Parameters against their delivered values (#534)
# --------------------------------------------------------------------------
# Each table the run reads: sheet, tag, key columns and compared columns (1-based). "*" compares
# every column after the first (a matrix); an empty tuple compares no column (a list, whose rows are
# only present or missing). The order is that of CORE_Params.ParameterTableNames.
PARAMETER_TABLES: tuple[tuple[str, str, tuple[int, ...], tuple[int, ...] | str], ...] = (
    ("Control", "SETTINGS", (1,), (2,)),
    ("P_General", "CORR_SCENARIOS", (1,), (2,)),
    ("P_General", "VEGA", (1,), (2,)),
    ("P_General", "VEGA_RW", (1, 2), (3,)),
    ("P_General", "VERTICES", (1,), (2,)),
    ("P_General", "AGGREGATION", (1,), (2,)),
    ("P_General", "CURRENCIES", (1,), ()),
    ("P_GIRR", "GIRR_RW", (1,), (2,)),
    ("P_GIRR", "GIRR_PARAMS", (1,), (2,)),
    ("P_GIRR", "GIRR_SPECIFIED_CCY", (1,), ()),
    ("P_GIRR", "GIRR_XCCY_BASES", (1,), ()),
    ("P_GIRR", "GIRR_GAMMA_PAIRS", (1, 2), (3,)),
    ("P_CSR", "CSR_BUCKETS", (1,), (3, 4, 5, 6)),
    ("P_CSR", "CSR_PARAMS", (1,), (2,)),
    ("P_CSR", "CSR_GAMMA_SECTOR", (1,), "*"),
    ("P_CSR", "CSR_GAMMA_RATING", (1,), "*"),
    ("P_CSR_SEC", "CSR_SEC_NCTP_BUCKETS", (1,), (4, 5)),
    ("P_CSR_SEC", "CSR_SEC_NCTP_PARAMS", (1,), (2,)),
    ("P_CSR_SEC", "CSR_SEC_CTP_BUCKETS", (1,), (3, 4, 5, 6)),
    ("P_CSR_SEC", "CSR_SEC_CTP_PARAMS", (1,), (2,)),
    ("P_CSR_SEC", "CSR_SEC_CTP_GAMMA_RATING", (1,), "*"),
    ("P_EQ", "EQ_BUCKETS", (1,), (3, 4, 5, 6)),
    ("P_EQ", "EQ_GAMMA", (1,), "*"),
    ("P_EQ", "EQ_PARAMS", (1,), (2,)),
    ("P_COM", "COM_BUCKETS", (1,), (3, 4, 5)),
    ("P_COM", "COM_PARAMS", (1,), (2,)),
    ("P_COM", "COM_GAMMA", (1,), "*"),
    ("P_General", "CURRENCY_MAP", (1,), (2, 3)),
    ("P_FX", "FX_PARAMS", (1,), (2,)),
    ("P_FX", "FX_RW_PAIRS", (1,), (2, 3)),
    ("P_FX", "FX_SPECIFIED_PAIRS", (1,), ()),
    ("P_DRC", "DRC_RW", (1,), (2,)),
    ("P_DRC", "DRC_SENIORITY", (1,), (2, 3)),
    ("P_DRC", "DRC_BUCKETS", (1,), ()),
    ("P_DRC", "DRC_PARAMS", (1,), (2,)),
    ("P_DRC", "DRC_SEC_PARAMS", (1,), (2,)),
    ("P_DRC", "DRC_SEC_BUCKETS", (1,), ()),
    ("P_RRAO", "RRAO_RW", (1,), (2, 3)),
)
DELIVERED_SHEET = "Delivered"
# The reporting currency is a choice of the run, not a parameter
EXCLUDED_KEYS = {("SETTINGS", "REPORTING_CCY")}
_FLAGS = {"TRUE": True, "YES": True, "Y": True, "1": True, "-1": True,
          "FALSE": False, "NO": False, "N": False, "0": False}


def _blank(v) -> bool:
    return v is None or (isinstance(v, str) and v.strip(" ") == "")


def _number_shown(x: float) -> str:
    """A number as the Log shows it: 15 significant digits and a dot, as CStr writes it."""
    return format(x, ".15g").upper()


def _value_key(v) -> str:
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    x = _number(v)
    return _number_shown(x) if x is not None else _text(v)


def _value_shown(v) -> str:
    if _blank(v):
        return "(blank)"
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, (int, float)):
        return _number_shown(float(v))
    return str(v).strip(" ")


def same_parameter_value(delivered, current) -> bool:
    """Whether a value is its delivered value as the run reads it: numbers by value, flags by
    their meaning, texts in upper case without the spaces around them."""
    if _blank(delivered) or _blank(current):
        return _blank(delivered) and _blank(current)
    if isinstance(delivered, bool):
        flag = current if isinstance(current, bool) else _FLAGS.get(_text(current))
        return flag is delivered
    d, c = _number(delivered), _number(current)
    if d is not None and c is not None and not isinstance(current, bool):
        return bool(abs(c - d) <= 1e-12 * max(1.0, abs(d), abs(c)))
    return _text(delivered) == _text(current)


def _cell(row: list[Any], column: int) -> Any:
    return row[column - 1] if column <= len(row) else None


def _caption(header: list[Any], column: int) -> str:
    return str(header[column - 1]).strip(" ") if column <= len(header) else str(column)


def _compare_table(sheet, tag, keys, compared, current, delivered) -> list[tuple[str, str, str, str, str]]:
    (_, rows), (header, copy) = current, delivered
    key_field = _caption(header, keys[0])

    def key(row, shown=False):
        value = _value_shown if shown else _value_key
        return ", ".join(value(_cell(row, k)) for k in keys)

    index: dict[str, list[Any]] = {}
    positions: dict[str, int] = {}
    for number, row in enumerate(copy, start=1):
        index.setdefault(key(row), row)
        positions.setdefault(key(row), number)
    found: list[tuple[str, str, str, str, str]] = []
    seen: set[str] = set()
    for position, row in enumerate(rows, start=1):
        k = key(row)
        if k in seen or (tag, k) in EXCLUDED_KEYS:
            continue
        seen.add(k)
        shown = key(row, True)
        if k not in index:
            found.append((sheet, f"[{tag}] row {shown} is not in the delivered table", shown, "PARAM-ADDED",
                          key_field))
            continue
        if compared == "*":
            columns = list(range(2, max(len(row), len(header)) + 1))
        else:
            columns = list(compared)
        details, first = [], ""
        # A matrix gives the column of each group by the position of its row: a moved row counts
        if compared == "*" and position != positions[k]:
            details.append(f"position is {position} (delivered {positions[k]})")
            first = key_field
        for column in columns:
            value, delivered_value = _cell(row, column), _cell(index[k], column)
            if not same_parameter_value(delivered_value, value):
                caption = _caption(header, column)
                first = first or caption
                name = f"column {caption}" if compared == "*" else caption
                details.append(f"{name} is {_value_shown(value)} (delivered {_value_shown(delivered_value)})")
        if details:
            found.append((sheet, f"[{tag}] row {shown}: " + "; ".join(details), shown, "PARAM-MODIFIED", first))
    for row in copy:
        k = key(row)
        if index[k] is row and k not in seen and (tag, k) not in EXCLUDED_KEYS:
            shown = key(row, True)
            found.append((sheet, f"[{tag}] row {shown} of the delivered table is missing", shown, "PARAM-REMOVED",
                          key_field))
    return found


def parameter_findings(wb) -> tuple[str, list[tuple[str, str, str, str, str]]]:
    """The status of the parameters against their delivered copies on the hidden sheet Delivered,
    and one finding (source, message, reference, code, field) per key or row that differs, in the
    order of the run: AS DELIVERED, MODIFIED or NOT COMPARED."""
    copies = _tables(wb[DELIVERED_SHEET], flags=True) if DELIVERED_SHEET in wb.sheetnames else {}
    found: list[tuple[str, str, str, str, str]] = []
    missing = []
    for sheet, tag, keys, compared in PARAMETER_TABLES:
        if tag not in copies:
            missing.append((sheet, tag))
            continue
        found += _compare_table(sheet, tag, keys, compared, _tables(wb[sheet], flags=True)[tag], copies[tag])
    if len(missing) == len(PARAMETER_TABLES):
        found.append((DELIVERED_SHEET, f"The workbook keeps no delivered parameters (sheet {DELIVERED_SHEET}); "
                      "the parameters were not compared", "", "PARAM-DELIVERED-MISSING", DELIVERED_SHEET))
    else:
        found += [(sheet, f"[{tag}] has no delivered copy on {DELIVERED_SHEET}; not compared", tag,
                   "PARAM-TABLE-NOT-DELIVERED", DELIVERED_SHEET) for sheet, tag in missing]
    modified = any(f[3] in ("PARAM-MODIFIED", "PARAM-ADDED", "PARAM-REMOVED") for f in found)
    status = "MODIFIED" if modified else "NOT COMPARED" if missing else "AS DELIVERED"
    return status, found


# ---------------------------------------------------------------------------
# The state of the outputs (#596)
# ---------------------------------------------------------------------------
# A run keeps on Results the fingerprint of what it read; CORE_Staging.RunFingerprint
# computes it and the functions below compute the same text for a workbook saved by
# LibreOffice, whose Boolean cells are numbers in a TRUE/FALSE format and whose numbers keep
# fifteen significant digits.
_HASH = ((131, 2147483647), (257, 2147483629))
_FEED_BLANK, _FEED_TEXT, _FEED_NUMBER, _FEED_BOOLEAN, _FEED_ROW_END = 1, 2, 3, 4, 6
# Input sheets in the order of the run, the columns the run reads and the flag column (0 for none)
RUN_INPUTS = (("In_Delta", 7, 0), ("In_Vega", 8, 0), ("In_Curvature", 8, 8), ("In_DRC", 9, 0),
              ("In_DRC_SEC", 11, 0), ("In_RRAO", 3, 0))
OUTPUTS_STATE_CELLS = {"Results": "I1", "Out_Summary": "E1"}
RUN_FINGERPRINT_CELL = ("Results", "D1")


def _times_power_of_ten(magnitude: float, power: int) -> float:
    """CORE_Staging.TimesPowerOfTen: in two steps above 10^300, which would overflow alone."""
    if power <= 300:
        return magnitude * 10.0 ** power
    return (magnitude * 10.0 ** 150) * 10.0 ** (power - 150)


class _Fingerprint:
    """The two sums of CORE_Staging.RowsFingerprint."""

    def __init__(self) -> None:
        self.sums = [0, 0]

    def item(self, number: int) -> None:
        for index, (base, prime) in enumerate(_HASH):
            self.sums[index] = (self.sums[index] * base + number) % prime

    def text(self, value: str) -> None:
        units = value.encode("utf-16-le")
        self.item(len(units) // 2)
        for byte in units:
            self.item(byte)

    def number(self, value: float) -> None:
        """FeedNumber: the sign, the decimal exponent and the fifteen significant digits."""
        value = float(value)
        if value == 0:
            self.item(0)
            return
        self.item(1 if value > 0 else 2)
        magnitude = abs(value)
        exponent = math.floor(math.log(magnitude) / math.log(10.0))
        scaled = _times_power_of_ten(magnitude, 14 - exponent)
        while scaled >= 1e15:
            exponent += 1
            scaled = _times_power_of_ten(magnitude, 14 - exponent)
        while scaled < 1e14:
            exponent -= 1
            scaled = _times_power_of_ten(magnitude, 14 - exponent)
        digits = float(round(scaled))
        if digits >= 1e15:
            digits /= 10.0
            exponent += 1
        high = math.floor(digits / 2**25)
        self.item(exponent + 2000)
        self.item(int(high))
        self.item(int(digits - high * 2**25))

    def digits(self) -> str:
        return f"{self.sums[0]:08X}{self.sums[1]:08X}"


def rows_fingerprint(rows: list[list[Any]], exact_numbers: bool = True) -> str:
    """CORE_Staging.RowsFingerprint: sixteen hexadecimal digits, or an empty text for no row."""
    if not rows:
        return ""
    sums = _Fingerprint()
    for row in rows:
        for value in row:
            if value is None or value == "":
                sums.item(_FEED_BLANK)
            elif isinstance(value, str):
                sums.item(_FEED_TEXT)
                sums.text(value)
            elif isinstance(value, bool) and exact_numbers:
                sums.item(_FEED_NUMBER)
                sums.number(1 if value else 0)
            elif isinstance(value, bool):
                sums.item(_FEED_BOOLEAN)
                sums.item(1 if value else 0)
            elif isinstance(value, (int, float)) and exact_numbers:
                sums.item(_FEED_NUMBER)
                sums.number(value)
            else:
                raise ValueError(f"no fingerprint for {value!r}")
        sums.item(_FEED_ROW_END)
    return sums.digits()


def _run_input_rows(ws, ncols: int, flag_column: int) -> list[list[Any]]:
    """The rows of an input sheet as CORE_Input.ReadInputRows returns them."""
    width = max(ncols, 2)
    out = []
    for cells in ws.iter_rows(min_row=FIRST_DATA_ROW, min_col=FIRST_COL + 1, max_col=FIRST_COL + width):
        values = [c.value for c in cells]
        if _blank(values[0]) and _blank(values[1]):
            break
        if flag_column:
            values[flag_column - 1] = _cell_value(cells[flag_column - 1])
        out.append(values[:width])
    return out


def run_fingerprint(wb) -> str:
    """CORE_Staging.RunFingerprint for a workbook whose tables all read without an error: the
    tables on their key and compared columns, as TableKeptColumns keeps them."""
    joined = "R1"
    for sheet, ncols, flag_column in RUN_INPUTS:
        joined += f"|{sheet}!{rows_fingerprint(_run_input_rows(wb[sheet], ncols, flag_column))}"
    for sheet, tag, keys, compared in PARAMETER_TABLES:
        header, rows = _tables(wb[sheet])[tag]
        kept = range(2, len(header) + 1) if isinstance(compared, str) else compared
        columns = [*keys, *kept]
        picked = [[row[c - 1] if c <= len(header) else None for c in columns] for row in rows]
        joined += f"|{sheet}!{tag}!0!!{rows_fingerprint(picked)}"
    return rows_fingerprint([[joined]], exact_numbers=False)


def outputs_state(wb) -> str:
    """M_Main.OutputsState: CURRENT, OUT OF DATE or NONE."""
    sheet, cell = RUN_FINGERPRINT_CELL
    stored = str(wb[sheet][cell].value or "").strip()
    if not stored.startswith("FP"):
        return "NONE"
    return "CURRENT" if run_fingerprint(wb) == stored[2:] else "OUT OF DATE"
