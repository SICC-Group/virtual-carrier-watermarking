from __future__ import annotations

import argparse
import hashlib
import hmac
import json
import math
import re
import secrets
import unicodedata
import warnings
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime, timezone
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any, Dict, List, Tuple

import numpy as np
import openpyxl
import pandas as pd


SECRET_KEY = "MyWatermarkSecretKey"
MISSING_TOKEN = "__MISSING__"
WATERMARK_DELIMITER = "||"

DATA_TYPE_NUMERIC = "NUMERIC"
DATA_TYPE_DATETIME = "DATETIME"
DATA_TYPE_SHORT_TEXT = "SHORT_TEXT"
DATA_TYPE_LONG_TEXT_TOKEN = "LONG_TEXT_TOKEN"
DATA_TYPE_MISSING = "MISSING"

COLUMN_CLASS_CORE = "core"
COLUMN_CLASS_SECONDARY = "unique_or_high_cardinality"
COLUMN_CLASS_LOW = "low_information"

DEFAULT_NMI_THRESHOLD = None
DYNAMIC_NMI_MIN_THRESHOLD = 0.05
DYNAMIC_NMI_QUANTILE = 0.75
DYNAMIC_NMI_STD_FACTOR = 0.50

ZWC_0 = "\u200c"
ZWC_1 = "\u200d"
ZERO_WIDTH_CHARS = (ZWC_0, ZWC_1)
MAPPING_ID_ALPHABET = "0123456789abcdef"
DATETIME_HINT_RE = re.compile(
    r"(\d{4}[-/.\u5e74]\d{1,2})|"
    r"(\d{1,2}[-/.]\d{1,2}[-/.]\d{2,4})|"
    r"(\d{1,2}:\d{2})"
)

CONSTANT_WEIGHT_CODES = (
    "000111",
    "001011",
    "001101",
    "001110",
    "010011",
    "010101",
    "010110",
    "011001",
    "011010",
    "011100",
    "100011",
    "100101",
    "100110",
    "101001",
    "101010",
    "101100",
    "110001",
    "110010",
    "110100",
    "111000",
)

DIGIT_CONSTANT_WEIGHT_CODES = {
    str(index): code for index, code in enumerate(CONSTANT_WEIGHT_CODES[:10])
}
NUMERIC_SYMBOL_CODES = {
    "-": CONSTANT_WEIGHT_CODES[10],
    ".": CONSTANT_WEIGHT_CODES[11],
    "+": CONSTANT_WEIGHT_CODES[12],
}
NUMERIC_CONSTANT_WEIGHT_CODES = {
    **DIGIT_CONSTANT_WEIGHT_CODES,
    **NUMERIC_SYMBOL_CODES,
}


@dataclass
class MaterialTable:
    data: pd.DataFrame
    read_info: Dict[str, Any]


@dataclass
class WatermarkConfig:
    high_missing_ratio: float = 0.50
    max_unique_ratio: float = 0.20
    nmi_threshold: float | None = DEFAULT_NMI_THRESHOLD
    numeric_nmi_bins: int = 10
    numeric_precision: int = 6
    numeric_precision_by_column: Dict[str, int] = field(default_factory=dict)
    long_text_threshold: int = 64
    long_text_token_size: int = 4
    core_column_weight: float = 3.0
    secondary_column_weight: float = 1.0
    low_information_column_weight: float = 0.25
    datetime_parse_rate: float = 0.90
    numeric_parse_rate: float = 0.90
    hash_prefix_hex_length: int = 64
    max_records_per_bit: int | None = None
    mapping_id_length: int = 8

    def precision_for(self, field_name: str) -> int:
        return int(self.numeric_precision_by_column.get(field_name, self.numeric_precision))


def make_unique(names: List[str]) -> List[str]:
    used: Dict[str, int] = {}
    result: List[str] = []
    for name in names:
        base = name or "Unnamed"
        count = used.get(base, 0)
        result.append(base if count == 0 else f"{base}__{count + 1}")
        used[base] = count + 1
    return result


def strip_zero_width(value: Any) -> str:
    if value is None:
        return ""
    text = str(value)
    for char in ZERO_WIDTH_CHARS:
        text = text.replace(char, "")
    return text


def is_missing_value(value: Any) -> bool:
    if value is None:
        return True
    try:
        if pd.isna(value):
            return True
    except (TypeError, ValueError):
        pass
    text = strip_zero_width(value).strip()
    return text.lower() in {"", "nan", "none", "null", "<na>"}


def normalize_common_text(value: Any) -> str:
    if is_missing_value(value):
        return MISSING_TOKEN

    text = strip_zero_width(value)
    text = unicodedata.normalize("NFKC", text)
    text = re.sub(r"[\u2010\u2011\u2012\u2013\u2014\u2015\u2212\uff0d]", "-", text)
    text = re.sub(r"\s+", " ", text).strip().lower()

    if text in {"", "nan", "none", "null", "<na>"}:
        return MISSING_TOKEN
    return text


def decimal_from_value(value: Any) -> Decimal | None:
    if is_missing_value(value):
        return None
    if isinstance(value, bool):
        return None

    text = normalize_common_text(value).replace(",", "")
    if text == MISSING_TOKEN:
        return None

    try:
        number = Decimal(text)
    except (InvalidOperation, ValueError):
        return None

    if not number.is_finite():
        return None
    return number


def normalize_numeric_value(value: Any, precision: int) -> str:
    number = decimal_from_value(value)
    if number is None:
        return MISSING_TOKEN

    quant = Decimal("1").scaleb(-precision)
    try:
        number = number.quantize(quant, rounding=ROUND_HALF_UP)
    except InvalidOperation:
        return MISSING_TOKEN
    return format(number, "f")


def normalize_datetime_value(value: Any) -> str:
    if is_missing_value(value):
        return MISSING_TOKEN

    try:
        if isinstance(value, datetime):
            timestamp = pd.Timestamp(value)
        elif isinstance(value, date):
            timestamp = pd.Timestamp(datetime.combine(value, datetime.min.time()))
        else:
            timestamp = pd.to_datetime(value, errors="coerce")
    except (TypeError, ValueError, OverflowError):
        return MISSING_TOKEN

    if pd.isna(timestamp):
        return MISSING_TOKEN

    try:
        return str(int(pd.Timestamp(timestamp).value // 1_000_000_000))
    except (ValueError, OverflowError):
        return MISSING_TOKEN


def parse_numeric_series(series: pd.Series) -> pd.Series:
    values = series.map(decimal_from_value)
    return pd.to_numeric(values.map(lambda item: str(item) if item is not None else np.nan))


def parse_datetime_series(series: pd.Series) -> pd.Series:
    if pd.api.types.is_datetime64_any_dtype(series):
        return pd.to_datetime(series, errors="coerce")

    def looks_datetime_like(value: Any) -> bool:
        if decimal_from_value(value) is not None:
            return False
        text = normalize_common_text(value)
        if text == MISSING_TOKEN:
            return False
        return bool(DATETIME_HINT_RE.search(text))

    result = pd.Series(pd.NaT, index=series.index, dtype="datetime64[ns]")
    candidates = series[series.map(looks_datetime_like)]
    if candidates.empty:
        return result

    with warnings.catch_warnings():
        warnings.simplefilter("ignore", UserWarning)
        result.loc[candidates.index] = pd.to_datetime(candidates, errors="coerce")
    return result


def infer_column_data_type(series: pd.Series, config: WatermarkConfig) -> str:
    non_missing = series[~series.map(is_missing_value)]
    if non_missing.empty:
        return DATA_TYPE_SHORT_TEXT

    if pd.api.types.is_datetime64_any_dtype(series):
        return DATA_TYPE_DATETIME

    numeric_rate = parse_numeric_series(non_missing).notna().mean()
    if numeric_rate >= config.numeric_parse_rate:
        return DATA_TYPE_NUMERIC

    datetime_rate = parse_datetime_series(non_missing).notna().mean()
    if datetime_rate >= config.datetime_parse_rate:
        return DATA_TYPE_DATETIME

    text_lengths = non_missing.map(normalize_common_text).map(len)
    if (
            float((text_lengths >= config.long_text_threshold).mean()) >= 0.50
            or float(text_lengths.mean()) >= config.long_text_threshold
            or int(text_lengths.max()) >= config.long_text_threshold * 2
    ):
        return DATA_TYPE_LONG_TEXT_TOKEN

    return DATA_TYPE_SHORT_TEXT


def text_to_bits(text: str) -> str:
    return "".join(format(byte, "08b") for byte in text.encode("utf-8"))


def bits_to_text(bits: str) -> str:
    if not bits or "?" in bits:
        return ""
    usable_length = (len(bits) // 8) * 8
    data = bytes(
        int(bits[index : index + 8], 2)
        for index in range(0, usable_length, 8)
    )
    return data.decode("utf-8", errors="replace")


def generate_original_watermark_bits(user_id: str, data_id: str) -> tuple[str, str]:
    watermark_text = f"{user_id}{WATERMARK_DELIMITER}{data_id}"
    return watermark_text, text_to_bits(watermark_text)


def safe_filename_part(value: str, fallback: str) -> str:
    text = unicodedata.normalize("NFKC", str(value)).strip()
    safe_text = re.sub(r"[^\w.-]+", "_", text).strip("._")
    return safe_text or fallback


def default_mapping_path(input_path: str | Path, user_id: str, data_id: str) -> Path:
    path = Path(input_path)
    input_name = safe_filename_part(path.stem, "input")
    user_name = safe_filename_part(user_id, "user")
    data_name = safe_filename_part(data_id, "data")
    return path.with_name(f"mapping.json")


def encode_decimal_constant_weight(normalized_value: str) -> str:
    bits: List[str] = []
    for char in normalized_value:
        code = NUMERIC_CONSTANT_WEIGHT_CODES.get(char)
        if code is None:
            raise ValueError(
                f"Unsupported numeric character {char!r} in normalized value {normalized_value!r}."
            )
        bits.append(code)
    return "".join(bits)


def encode_virtual_content(data_type: str, normalized_content: str) -> str:
    if data_type in {DATA_TYPE_NUMERIC, DATA_TYPE_DATETIME}:
        return encode_decimal_constant_weight(normalized_content)
    return text_to_bits(normalized_content)


def read_material_excel(
        path: str | Path,
        sheet_name: str | int = 0,
        max_header_scan: int = 10,
) -> tuple[pd.DataFrame, Dict[str, Any]]:
    raw_original = pd.read_excel(
        path,
        sheet_name=sheet_name,
        header=None,
        engine="openpyxl",
    )

    row_mask = ~raw_original.isna().all(axis=1)
    col_mask = ~raw_original.isna().all(axis=0)
    source_rows = [int(index) + 1 for index, keep in row_mask.items() if keep]
    source_cols = [int(index) + 1 for index, keep in col_mask.items() if keep]

    raw = raw_original.loc[row_mask, col_mask].reset_index(drop=True)
    raw.columns = range(raw.shape[1])

    if raw.empty:
        raise ValueError("Excel does not contain readable table data.")

    ratios = [
        raw.iloc[index].notna().mean()
        for index in range(min(max_header_scan, len(raw)))
    ]

    header2 = None
    for index, ratio in enumerate(ratios):
        if ratio >= 0.60:
            header2 = index
            break
    if header2 is None:
        header2 = int(np.argmax(ratios))

    use_two_header_rows = False
    if header2 > 0:
        previous = raw.iloc[header2 - 1]
        current = raw.iloc[header2]
        nonempty_previous = previous.dropna()
        text_ratio = (
            np.mean([isinstance(item, str) for item in nonempty_previous])
            if len(nonempty_previous)
            else 0.0
        )

        if previous.notna().mean() < current.notna().mean() and text_ratio >= 0.70:
            use_two_header_rows = True

    if use_two_header_rows:
        level1 = raw.iloc[header2 - 1].ffill()
        level2 = raw.iloc[header2]
        column_names: List[str] = []
        for first, second in zip(level1, level2):
            first = "" if pd.isna(first) else str(first).strip()
            second = "" if pd.isna(second) else str(second).strip()
            column_names.append(f"{first}::{second}" if first and second else second or first or "Unnamed")

        data_start = header2 + 1
        header_rows = 2
    else:
        column_names = [
            "Unnamed" if pd.isna(item) else str(item).strip()
            for item in raw.iloc[header2]
        ]
        data_start = header2 + 1
        header_rows = 1

    column_names = make_unique(column_names)
    data = raw.iloc[data_start:].copy()
    data.columns = column_names

    nonempty_data_mask = ~data.isna().all(axis=1)
    data_source_rows = [
        source_rows[data_start + offset]
        for offset, keep in enumerate(nonempty_data_mask.tolist())
        if keep
    ]
    data = data.loc[nonempty_data_mask].reset_index(drop=True)

    source_column_map = {
        field: source_cols[index]
        for index, field in enumerate(column_names)
    }

    return data, {
        "header_rows": header_rows,
        "data_start_excel_row": data_start + 1,
        "data_start_source_excel_row": (
            source_rows[data_start] if data_start < len(source_rows) else None
        ),
        "source_rows": data_source_rows,
        "source_columns": source_column_map,
        "source_row_count": len(source_rows),
        "source_column_count": len(source_cols),
    }


def read_material_table(path: str | Path, sheet_name: str | int = 0) -> MaterialTable:
    data, read_info = read_material_excel(path, sheet_name=sheet_name)
    return MaterialTable(data=data, read_info=read_info)


def entropy_from_counts(counts: np.ndarray) -> float:
    values = np.asarray(counts, dtype=float)
    total = values.sum()
    if total <= 0:
        return 0.0
    probabilities = values / total
    probabilities = probabilities[probabilities > 0]
    return float(-(probabilities * np.log(probabilities)).sum())


def normalized_entropy_value(entropy: float, unique_count: int) -> float:
    if unique_count <= 1:
        return 0.0
    return float(entropy / math.log(unique_count))


def numeric_nmi_bin_count(
        non_missing_count: int,
        unique_count: int,
        max_bins: int,
) -> int:
    if non_missing_count <= 1 or unique_count <= 1:
        return max(1, unique_count)

    sample_limited_bins = max(2, int(math.sqrt(non_missing_count)))
    return max(2, min(max_bins, unique_count, sample_limited_bins))


def equal_frequency_binned_numeric_series(
        normalized: pd.Series,
        max_bins: int,
) -> pd.Series:
    numeric = pd.to_numeric(normalized.replace(MISSING_TOKEN, np.nan), errors="coerce")
    result = pd.Series(MISSING_TOKEN, index=normalized.index, dtype="object")
    values = numeric.dropna()
    unique_count = int(values.nunique(dropna=True))

    if unique_count <= 1:
        result.loc[values.index] = normalized.loc[values.index].astype(str)
        return result

    bin_count = numeric_nmi_bin_count(
        non_missing_count=len(values),
        unique_count=unique_count,
        max_bins=max_bins,
    )

    try:
        bins = pd.qcut(values, q=bin_count, labels=False, duplicates="drop")
    except ValueError:
        try:
            bins = pd.cut(values, bins=bin_count, labels=False, duplicates="drop")
        except ValueError:
            result.loc[values.index] = normalized.loc[values.index].astype(str)
            return result

    if bins.isna().all():
        result.loc[values.index] = normalized.loc[values.index].astype(str)
        return result

    valid_bins = bins.dropna().astype(int)
    result.loc[valid_bins.index] = valid_bins.map(lambda value: f"bin_{value}")

    missing_bins = bins[bins.isna()]
    if not missing_bins.empty:
        result.loc[missing_bins.index] = normalized.loc[missing_bins.index].astype(str)

    return result


def normalize_column_for_profile(
        series: pd.Series,
        field_name: str,
        inferred_type: str,
        config: WatermarkConfig,
) -> pd.Series:
    if inferred_type == DATA_TYPE_NUMERIC:
        precision = config.precision_for(field_name)
        return series.map(lambda value: normalize_numeric_value(value, precision))

    if inferred_type == DATA_TYPE_DATETIME:
        return series.map(normalize_datetime_value)

    return series.map(normalize_common_text)


def discretize_column_for_nmi(
        normalized: pd.Series,
        inferred_type: str,
        config: WatermarkConfig,
) -> pd.Series:
    if inferred_type in {DATA_TYPE_NUMERIC, DATA_TYPE_DATETIME}:
        return equal_frequency_binned_numeric_series(
            normalized=normalized,
            max_bins=config.numeric_nmi_bins,
        )
    return normalized.astype(str)


def profile_columns(
        data: pd.DataFrame,
        config: WatermarkConfig,
) -> tuple[pd.DataFrame, Dict[str, pd.Series]]:
    row_count = len(data)
    profiles: List[Dict[str, Any]] = []
    comparable_columns: Dict[str, pd.Series] = {}

    for field_name in data.columns:
        inferred_type = infer_column_data_type(data[field_name], config)
        normalized = normalize_column_for_profile(
            data[field_name],
            field_name=field_name,
            inferred_type=inferred_type,
            config=config,
        )
        comparable = discretize_column_for_nmi(
            normalized=normalized,
            inferred_type=inferred_type,
            config=config,
        )
        comparable_columns[field_name] = comparable

        value_counts = normalized.value_counts(dropna=False)
        unique_count = len(value_counts)
        unique_ratio = unique_count / max(row_count, 1)
        missing_ratio = float((normalized == MISSING_TOKEN).mean())
        entropy = entropy_from_counts(value_counts.to_numpy())
        normalized_entropy = normalized_entropy_value(entropy, unique_count)

        if unique_count <= 1:
            role = "constant"
        elif missing_ratio >= config.high_missing_ratio:
            role = "high_missing"
        elif inferred_type == DATA_TYPE_LONG_TEXT_TOKEN:
            role = "unique_or_high_cardinality"
        elif unique_count >= row_count or unique_ratio > config.max_unique_ratio:
            role = "unique_or_high_cardinality"
        else:
            role = "candidate"

        profiles.append(
            {
                "field": field_name,
                "inferred_type": inferred_type,
                "unique_count": unique_count,
                "unique_ratio": unique_ratio,
                "entropy": entropy,
                "normalized_entropy": normalized_entropy,
                "missing_ratio": missing_ratio,
                "role": role,
            }
        )

    return pd.DataFrame(profiles), comparable_columns


def normalized_mutual_information(first: pd.Series, second: pd.Series) -> float:
    table = pd.crosstab(first, second)
    matrix = table.to_numpy(dtype=float)
    total = matrix.sum()

    if total == 0:
        return 0.0

    joint = matrix / total
    px = joint.sum(axis=1, keepdims=True)
    py = joint.sum(axis=0, keepdims=True)

    mask = joint > 0
    mutual_information = np.sum(joint[mask] * np.log(joint[mask] / (px @ py)[mask]))

    hx = entropy_from_counts(table.sum(axis=1).to_numpy())
    hy = entropy_from_counts(table.sum(axis=0).to_numpy())

    if hx == 0 or hy == 0:
        return 0.0

    return float(mutual_information / math.sqrt(hx * hy))


def dynamic_nmi_threshold(
        nmi_values: List[float],
        manual_threshold: float | None,
) -> tuple[float, str]:
    if manual_threshold is not None:
        return float(manual_threshold), "manual"

    values = np.asarray(
        [float(value) for value in nmi_values if value is not None and np.isfinite(value)],
        dtype=float,
    )
    positive_values = values[values > 0]
    if len(positive_values) == 0:
        return 1.0, "dynamic_no_positive_edges"

    q_value = float(np.quantile(positive_values, DYNAMIC_NMI_QUANTILE))
    mean_value = float(np.mean(positive_values))
    std_value = float(np.std(positive_values))
    strongest = float(np.max(positive_values))

    threshold = max(
        DYNAMIC_NMI_MIN_THRESHOLD,
        q_value,
        mean_value + DYNAMIC_NMI_STD_FACTOR * std_value,
        )
    if strongest < DYNAMIC_NMI_MIN_THRESHOLD:
        return DYNAMIC_NMI_MIN_THRESHOLD, "dynamic_below_minimum"

    return min(threshold, strongest), "dynamic"


def connected_components(nodes: List[str], edges: List[Tuple[str, str]]) -> List[List[str]]:
    graph = {node: set() for node in nodes}
    order = {node: index for index, node in enumerate(nodes)}

    for left, right in edges:
        graph[left].add(right)
        graph[right].add(left)

    visited = set()
    components: List[List[str]] = []
    for node in nodes:
        if node in visited:
            continue

        stack = [node]
        visited.add(node)
        component: List[str] = []

        while stack:
            current = stack.pop()
            component.append(current)
            for neighbor in graph[current]:
                if neighbor not in visited:
                    visited.add(neighbor)
                    stack.append(neighbor)

        components.append(sorted(component, key=order.__getitem__))

    return components


def evaluate_component(
        component: List[str],
        comparable_columns: Dict[str, pd.Series],
        row_count: int,
) -> Dict[str, Any]:
    signature_frame = pd.DataFrame(
        {field_name: comparable_columns[field_name] for field_name in component}
    )
    signatures = signature_frame.astype(str).agg("\x1f".join, axis=1)
    counts = signatures.value_counts()
    combination_count = len(counts)

    repeated_rows = int(counts[counts >= 2].sum())
    repeated_coverage = repeated_rows / max(row_count, 1)
    balance = normalized_entropy_value(
        entropy_from_counts(counts.to_numpy()),
        combination_count,
    )
    max_reasonable_groups = max(2, min(100, int(2 * math.sqrt(max(row_count, 1)))))
    combination_score = min(combination_count / max_reasonable_groups, 1.0)

    score = (
            4.0 * min(len(component), 10)
            + 2.0 * combination_score
            + 5.0 * repeated_coverage
            + 2.0 * balance
    )

    return {
        "score": float(score),
        "fields": component,
        "node_count": len(component),
        "combination_count": int(combination_count),
        "repeated_coverage": float(repeated_coverage),
        "balance": float(balance),
    }


def analyze_column_weights(data: pd.DataFrame, config: WatermarkConfig) -> Dict[str, Any]:
    row_count = len(data)
    if row_count == 0:
        raise ValueError("The table data area has no valid rows.")

    column_profile, comparable_columns = profile_columns(data, config=config)
    candidate_fields = column_profile.loc[
        column_profile["role"] == "candidate",
        "field",
    ].tolist()

    nmi_records: List[Dict[str, Any]] = []
    nmi_matrix = pd.DataFrame(
        np.eye(len(candidate_fields)),
        index=candidate_fields,
        columns=candidate_fields,
        dtype=float,
    )

    for index, left in enumerate(candidate_fields):
        for right in candidate_fields[index + 1 :]:
            nmi_value = normalized_mutual_information(
                comparable_columns[left],
                comparable_columns[right],
            )
            nmi_matrix.loc[left, right] = nmi_value
            nmi_matrix.loc[right, left] = nmi_value
            nmi_records.append(
                {
                    "field_1": left,
                    "field_2": right,
                    "nmi": nmi_value,
                }
            )

    alpha_nmi, alpha_nmi_source = dynamic_nmi_threshold(
        [record["nmi"] for record in nmi_records],
        manual_threshold=config.nmi_threshold,
    )
    edges = [
        (record["field_1"], record["field_2"])
        for record in nmi_records
        if record["nmi"] >= alpha_nmi
    ]

    components = connected_components(candidate_fields, edges)
    component_evaluations = [
        evaluate_component(
            component=component,
            comparable_columns=comparable_columns,
            row_count=row_count,
        )
        for component in components
    ]
    component_evaluations.sort(key=lambda item: item["score"], reverse=True)

    connected_evaluations = [
        item for item in component_evaluations if item["node_count"] >= 2
    ]
    selected_fields = connected_evaluations[0]["fields"] if connected_evaluations else []
    if selected_fields:
        column_profile.loc[
            column_profile["field"].isin(selected_fields),
            "role",
        ] = "core"

    column_weights: Dict[str, Dict[str, Any]] = {}
    for _, row in column_profile.iterrows():
        field_name = str(row["field"])
        role = str(row["role"])

        if role == "core":
            weight_class = COLUMN_CLASS_CORE
            vote_weight = config.core_column_weight
        elif role in {"constant", "high_missing"}:
            weight_class = COLUMN_CLASS_LOW
            vote_weight = config.low_information_column_weight
        else:
            weight_class = COLUMN_CLASS_SECONDARY
            vote_weight = config.secondary_column_weight

        column_weights[field_name] = {
            "role": role,
            "weight_class": weight_class,
            "vote_weight": float(vote_weight),
            "inferred_type": row["inferred_type"],
            "unique_count": int(row["unique_count"]),
            "unique_ratio": float(row["unique_ratio"]),
            "entropy": float(row["entropy"]),
            "normalized_entropy": float(row["normalized_entropy"]),
            "missing_ratio": float(row["missing_ratio"]),
        }

    return {
        "column_profile": column_profile,
        "candidate_fields": candidate_fields,
        "selected_core_fields": selected_fields,
        "nmi_records": nmi_records,
        "nmi_matrix": nmi_matrix,
        "alpha_nmi": alpha_nmi,
        "alpha_nmi_source": alpha_nmi_source,
        "graph_edges": edges,
        "connected_components": components,
        "component_summary": component_evaluations,
        "column_weights": column_weights,
    }


def split_long_text_tokens(normalized_text: str, token_size: int) -> List[str]:
    if normalized_text == MISSING_TOKEN:
        return []

    size = max(1, int(token_size))
    tokens: List[str] = []
    for index in range(0, len(normalized_text), size):
        token = normalize_common_text(normalized_text[index : index + size])
        if token != MISSING_TOKEN:
            tokens.append(token)
    return tokens


def carriers_for_cell(
        value: Any,
        field_name: str,
        row_index: int,
        column_type: str,
        config: WatermarkConfig,
) -> List[Dict[str, Any]]:
    if is_missing_value(value):
        return [
            {
                "row_index": int(row_index),
                "field": field_name,
                "token_index": 0,
                "data_type": DATA_TYPE_MISSING,
                "normalized_content": MISSING_TOKEN,
                "virtual_code": encode_virtual_content(DATA_TYPE_MISSING, MISSING_TOKEN),
            }
        ]

    if column_type == DATA_TYPE_NUMERIC:
        normalized = normalize_numeric_value(value, config.precision_for(field_name))
        if normalized == MISSING_TOKEN:
            data_type = DATA_TYPE_MISSING
        else:
            data_type = DATA_TYPE_NUMERIC
        return [
            {
                "row_index": int(row_index),
                "field": field_name,
                "token_index": 0,
                "data_type": data_type,
                "normalized_content": normalized,
                "virtual_code": encode_virtual_content(data_type, normalized),
            }
        ]

    if column_type == DATA_TYPE_DATETIME:
        normalized = normalize_datetime_value(value)
        if normalized == MISSING_TOKEN:
            data_type = DATA_TYPE_MISSING
        else:
            data_type = DATA_TYPE_DATETIME
        return [
            {
                "row_index": int(row_index),
                "field": field_name,
                "token_index": 0,
                "data_type": data_type,
                "normalized_content": normalized,
                "virtual_code": encode_virtual_content(data_type, normalized),
            }
        ]

    normalized_text = normalize_common_text(value)
    use_long_text_tokens = (
            column_type == DATA_TYPE_LONG_TEXT_TOKEN
            or len(normalized_text) >= config.long_text_threshold
    )
    if use_long_text_tokens:
        tokens = split_long_text_tokens(normalized_text, config.long_text_token_size)
        return [
            {
                "row_index": int(row_index),
                "field": field_name,
                "token_index": token_index,
                "data_type": DATA_TYPE_LONG_TEXT_TOKEN,
                "normalized_content": token,
                "virtual_code": encode_virtual_content(DATA_TYPE_LONG_TEXT_TOKEN, token),
            }
            for token_index, token in enumerate(tokens)
        ]

    return [
        {
            "row_index": int(row_index),
            "field": field_name,
            "token_index": 0,
            "data_type": DATA_TYPE_SHORT_TEXT,
            "normalized_content": normalized_text,
            "virtual_code": encode_virtual_content(DATA_TYPE_SHORT_TEXT, normalized_text),
        }
    ]


def build_base_carriers(
        table: MaterialTable,
        column_weights_result: Dict[str, Any],
        config: WatermarkConfig,
) -> List[Dict[str, Any]]:
    weights_by_field = column_weights_result["column_weights"]
    carriers: List[Dict[str, Any]] = []

    for field_name in table.data.columns:
        column_type = weights_by_field[field_name]["inferred_type"]
        for row_index, value in table.data[field_name].items():
            carriers.extend(
                carriers_for_cell(
                    value=value,
                    field_name=field_name,
                    row_index=int(row_index),
                    column_type=column_type,
                    config=config,
                )
            )

    return carriers


def keyed_hash(secret_key: str, message: str) -> str:
    return hmac.new(
        secret_key.encode("utf-8"),
        message.encode("utf-8"),
        hashlib.sha256,
    ).hexdigest()


def base_hash_message(data_type: str, normalized_content: str) -> str:
    return f"{data_type}{WATERMARK_DELIMITER}{normalized_content}"


def content_hash_message(data_type: str, normalized_content: str, counter: int) -> str:
    return f"{data_type}{WATERMARK_DELIMITER}{normalized_content}{WATERMARK_DELIMITER}{counter}"


def assign_content_hashes(
        base_carriers: List[Dict[str, Any]],
        secret_key: str,
) -> List[Dict[str, Any]]:
    frequencies = Counter(
        (carrier["field"], carrier["data_type"], carrier["normalized_content"])
        for carrier in base_carriers
    )
    occurrence_counters: Dict[Tuple[str, str, str], int] = defaultdict(int)
    hashed_carriers: List[Dict[str, Any]] = []

    for carrier in base_carriers:
        counter_key = (
            carrier["field"],
            carrier["data_type"],
            carrier["normalized_content"],
        )
        occurrence_counters[counter_key] += 1
        occurrence_counter = occurrence_counters[counter_key]
        base_message = base_hash_message(
            data_type=carrier["data_type"],
            normalized_content=carrier["normalized_content"],
        )
        message = content_hash_message(
            data_type=carrier["data_type"],
            normalized_content=carrier["normalized_content"],
            counter=occurrence_counter,
        )
        hashed_carrier = {
            **carrier,
            "occurrence_counter": occurrence_counter,
            "content_frequency_in_column": int(frequencies[counter_key]),
            "base_hash": keyed_hash(secret_key, base_message),
            "cell_hash": keyed_hash(secret_key, message),
        }
        hashed_carriers.append(hashed_carrier)

    return hashed_carriers


def prepare_hashed_carriers(
        table: MaterialTable,
        column_weights_result: Dict[str, Any],
        config: WatermarkConfig,
        secret_key: str,
) -> List[Dict[str, Any]]:
    base_carriers = build_base_carriers(
        table=table,
        column_weights_result=column_weights_result,
        config=config,
    )
    return assign_content_hashes(base_carriers, secret_key=secret_key)


def select_virtual_position(
        virtual_code: str,
        target_bit: str,
        cell_hash: str,
) -> int | None:
    positions = [
        index
        for index, bit in enumerate(virtual_code)
        if bit == target_bit
    ]
    if not positions:
        return None

    selector = int(cell_hash, 16)
    return positions[selector % len(positions)]


def assigned_watermark_bit_index(carrier: Dict[str, Any], bit_length: int) -> int:
    base_index = int(carrier["base_hash"], 16) % bit_length
    occurrence_counter = int(carrier["occurrence_counter"])
    return (base_index + occurrence_counter) % bit_length


def build_mapping_records(
        hashed_carriers: List[Dict[str, Any]],
        watermark_bits: str,
        config: WatermarkConfig,
) -> tuple[List[List[Any]], Dict[str, Any]]:
    if not watermark_bits:
        raise ValueError("The original watermark bit sequence cannot be empty.")

    bit_length = len(watermark_bits)
    hash_prefix_hex_length = max(8, min(64, int(config.hash_prefix_hex_length)))
    records_by_bit: Dict[int, List[Tuple[str, List[Any]]]] = defaultdict(list)
    skipped_no_position = 0
    skipped_empty_code = 0
    candidate_votes_by_bit_index: Counter = Counter()

    for carrier in hashed_carriers:
        virtual_code = carrier["virtual_code"]
        if not virtual_code:
            skipped_empty_code += 1
            continue

        bit_index = assigned_watermark_bit_index(carrier, bit_length)
        target_bit = watermark_bits[bit_index]
        position = select_virtual_position(
            virtual_code=virtual_code,
            target_bit=target_bit,
            cell_hash=carrier["cell_hash"],
        )
        if position is None:
            skipped_no_position += 1
            continue

        hash_key = carrier["cell_hash"][:hash_prefix_hex_length]
        records_by_bit[bit_index].append(
            (
                carrier["cell_hash"],
                [hash_key, int(position)],
            )
        )
        candidate_votes_by_bit_index[bit_index] += 1

    mapping_records: List[List[Any]] = []
    selected_votes_by_bit_index: Counter = Counter()
    dropped_by_bit_cap = 0
    for bit_index in range(bit_length):
        records = records_by_bit.get(bit_index, [])
        if config.max_records_per_bit is not None and len(records) > config.max_records_per_bit:
            records = sorted(records, key=lambda item: item[0])[: config.max_records_per_bit]
            dropped_by_bit_cap += len(records_by_bit[bit_index]) - len(records)

        for _, record in records:
            mapping_records.append(record)
            selected_votes_by_bit_index[bit_index] += 1

    hash_keys = [record[0] for record in mapping_records]
    hash_key_counts = Counter(hash_keys)
    repeated_hash_keys = sum(count - 1 for count in hash_key_counts.values() if count > 1)

    stats = {
        "input_carriers": len(hashed_carriers),
        "candidate_mapping_records": sum(candidate_votes_by_bit_index.values()),
        "mapping_records": len(mapping_records),
        "unique_mapping_hashes": len(hash_key_counts),
        "hash_prefix_hex_length": hash_prefix_hex_length,
        "repeated_hash_keys": repeated_hash_keys,
        "skipped_empty_virtual_code": skipped_empty_code,
        "skipped_no_matching_virtual_position": skipped_no_position,
        "dropped_by_bit_cap": dropped_by_bit_cap,
        "max_records_per_bit": config.max_records_per_bit,
        "candidate_covered_watermark_bits": len(candidate_votes_by_bit_index),
        "covered_watermark_bits": len(selected_votes_by_bit_index),
        "min_records_per_covered_bit": (
            min(selected_votes_by_bit_index.values()) if selected_votes_by_bit_index else 0
        ),
        "max_records_per_covered_bit": (
            max(selected_votes_by_bit_index.values()) if selected_votes_by_bit_index else 0
        ),
    }
    return mapping_records, stats


def sha256_text(text: str) -> str:
    return hashlib.sha256(text.encode("utf-8")).hexdigest()


def sha256_file(path: str | Path) -> str:
    digest = hashlib.sha256()
    with Path(path).open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def config_to_metadata(config: WatermarkConfig) -> Dict[str, Any]:
    return {
        "high_missing_ratio": config.high_missing_ratio,
        "max_unique_ratio": config.max_unique_ratio,
        "nmi_threshold": config.nmi_threshold,
        "numeric_nmi_bins": config.numeric_nmi_bins,
        "numeric_precision": config.numeric_precision,
        "numeric_precision_by_column": config.numeric_precision_by_column,
        "long_text_threshold": config.long_text_threshold,
        "long_text_token_size": config.long_text_token_size,
        "core_column_weight": config.core_column_weight,
        "secondary_column_weight": config.secondary_column_weight,
        "low_information_column_weight": config.low_information_column_weight,
        "datetime_parse_rate": config.datetime_parse_rate,
        "numeric_parse_rate": config.numeric_parse_rate,
        "hash_prefix_hex_length": config.hash_prefix_hex_length,
        "max_records_per_bit": config.max_records_per_bit,
        "mapping_id_length": config.mapping_id_length,
    }


def config_from_metadata(metadata: Dict[str, Any] | None) -> WatermarkConfig:
    metadata = metadata or {}
    return WatermarkConfig(
        high_missing_ratio=float(metadata.get("high_missing_ratio", 0.50)),
        max_unique_ratio=float(metadata.get("max_unique_ratio", 0.20)),
        nmi_threshold=metadata.get("nmi_threshold"),
        numeric_nmi_bins=int(metadata.get("numeric_nmi_bins", 10)),
        numeric_precision=int(metadata.get("numeric_precision", 6)),
        numeric_precision_by_column=dict(
            metadata.get("numeric_precision_by_column", {}) or {}
        ),
        long_text_threshold=int(metadata.get("long_text_threshold", 64)),
        long_text_token_size=int(metadata.get("long_text_token_size", 4)),
        core_column_weight=float(metadata.get("core_column_weight", 3.0)),
        secondary_column_weight=float(metadata.get("secondary_column_weight", 1.0)),
        low_information_column_weight=float(
            metadata.get("low_information_column_weight", 0.25)
        ),
        datetime_parse_rate=float(metadata.get("datetime_parse_rate", 0.90)),
        numeric_parse_rate=float(metadata.get("numeric_parse_rate", 0.90)),
        hash_prefix_hex_length=int(metadata.get("hash_prefix_hex_length", 64)),
        max_records_per_bit=(
            None
            if metadata.get("max_records_per_bit") is None
            else int(metadata["max_records_per_bit"])
        ),
        mapping_id_length=int(metadata.get("mapping_id_length", 8)),
    )


def to_jsonable(value: Any) -> Any:
    if isinstance(value, pd.DataFrame):
        return to_jsonable(value.to_dict(orient="records"))
    if isinstance(value, pd.Series):
        return to_jsonable(value.to_dict())
    if isinstance(value, np.integer):
        return int(value)
    if isinstance(value, np.floating):
        return float(value)
    if isinstance(value, np.ndarray):
        return to_jsonable(value.tolist())
    if isinstance(value, Counter):
        return {str(key): to_jsonable(item) for key, item in value.items()}
    if isinstance(value, dict):
        return {str(key): to_jsonable(item) for key, item in value.items()}
    if isinstance(value, list):
        return [to_jsonable(item) for item in value]
    if isinstance(value, tuple):
        return [to_jsonable(item) for item in value]
    if isinstance(value, Path):
        return str(value)
    return value


def save_json(data: Dict[str, Any], path: str | Path, compact: bool = False) -> None:
    output_path = Path(path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with output_path.open("w", encoding="utf-8") as handle:
        if compact:
            json.dump(to_jsonable(data), handle, ensure_ascii=False, separators=(",", ":"))
        else:
            json.dump(to_jsonable(data), handle, ensure_ascii=False, indent=2)


def load_json(path: str | Path) -> Dict[str, Any]:
    with Path(path).open("r", encoding="utf-8") as handle:
        return json.load(handle)


def default_blockchain_path(mapping_path: str | Path) -> Path:
    path = Path(mapping_path)
    return path.with_name("evidence.json")


def default_watermarked_path(input_path: str | Path) -> Path:
    path = Path(input_path)
    suffix = path.suffix or ".xlsx"
    return path.with_name(f"{path.stem}_watermarked{suffix}")


def bits_to_zero_width(bits: str) -> str:
    return "".join(ZWC_1 if bit == "1" else ZWC_0 for bit in bits)


def zero_width_to_bits(sequence: str) -> str:
    bits: List[str] = []
    for char in sequence:
        if char == ZWC_0:
            bits.append("0")
        elif char == ZWC_1:
            bits.append("1")
    return "".join(bits)


def encode_mapping_id_to_zero_width(mapping_id: str) -> str:
    return bits_to_zero_width(text_to_bits(mapping_id))


def decode_mapping_id_from_zero_width(sequence: str) -> str | None:
    if not sequence or len(sequence) % 8 != 0:
        return None

    bits = zero_width_to_bits(sequence)
    if len(bits) != len(sequence):
        return None

    decoded = bits_to_text(bits)
    return decoded or None


def zero_width_sequences(text: Any) -> List[str]:
    if text is None:
        return []

    sequences: List[str] = []
    current: List[str] = []
    for char in str(text):
        if char in ZERO_WIDTH_CHARS:
            current.append(char)
            continue

        if current:
            sequences.append("".join(current))
            current = []

    if current:
        sequences.append("".join(current))
    return sequences


def load_blockchain(blockchain_path: str | Path) -> Dict[str, Any]:
    path = Path(blockchain_path)
    if not path.exists():
        return {
            "version": "watermark_evidence_mock_v1",
            "records": {},
        }

    data = load_json(path)
    records = data.get("records", {})
    if isinstance(records, list):
        records = {
            str(record.get("MappingID") or record.get("mapping_id")): record
            for record in records
            if record.get("MappingID") or record.get("mapping_id")
        }
    elif not isinstance(records, dict):
        records = {}

    return {
        "version": data.get("version", "watermark_evidence_mock_v1"),
        "records": records,
    }


def save_blockchain(blockchain: Dict[str, Any], blockchain_path: str | Path) -> None:
    save_json(blockchain, blockchain_path)


def generate_unique_mapping_id(
        length: int,
        blockchain: Dict[str, Any],
) -> str:
    records = blockchain.get("records", {})
    size = max(1, int(length))
    while True:
        mapping_id = "".join(secrets.choice(MAPPING_ID_ALPHABET) for _ in range(size))
        if mapping_id not in records:
            return mapping_id


def write_blockchain_record(
        mapping_id: str,
        mapping_path: str | Path,
        mapping_file_sha256: str,
        blockchain_path: str | Path,
) -> Dict[str, Any]:
    blockchain = load_blockchain(blockchain_path)
    record = {
        "MappingID": mapping_id,
        "mapping_file_address": str(Path(mapping_path).resolve()),
        "mapping_file_sha256": mapping_file_sha256,
        "on_chain_timestamp": datetime.now(timezone.utc).isoformat(),
    }
    blockchain["records"][mapping_id] = record
    save_blockchain(blockchain, blockchain_path)
    return record


def read_blockchain_record(
        mapping_id: str,
        blockchain_path: str | Path,
) -> Dict[str, Any] | None:
    blockchain = load_blockchain(blockchain_path)
    record = blockchain.get("records", {}).get(mapping_id)
    if record is None:
        return None

    if "MappingID" not in record:
        record = {**record, "MappingID": mapping_id}
    return record


def mapping_path_from_chain_record(
        record: Dict[str, Any],
        blockchain_path: str | Path,
) -> Path:
    address = record.get("mapping_file_address") or record.get("offchain_storage_address")
    if not address:
        raise ValueError("The blockchain record does not contain a mapping file address.")

    mapping_path = Path(str(address))
    if not mapping_path.is_absolute():
        mapping_path = Path(blockchain_path).parent / mapping_path
    return mapping_path


def verify_mapping_file_against_record(
        record: Dict[str, Any],
        blockchain_path: str | Path,
) -> tuple[Path, str]:
    mapping_path = mapping_path_from_chain_record(record, blockchain_path)
    if not mapping_path.exists():
        raise FileNotFoundError(f"映射文件不存在：{mapping_path}")

    actual_hash = sha256_file(mapping_path)
    expected_hash = str(record.get("mapping_file_sha256", ""))
    if actual_hash != expected_hash:
        raise ValueError(
            "映射文件完整性校验失败，文件可能已被修改："
            f"链上哈希={expected_hash}，实际哈希={actual_hash}。"
        )
    return mapping_path, actual_hash


def worksheet_by_sheet_name(workbook: Any, sheet_name: str | int):
    if isinstance(sheet_name, int):
        return workbook.worksheets[sheet_name]
    if isinstance(sheet_name, str) and sheet_name.isdigit():
        return workbook.worksheets[int(sheet_name)]
    return workbook[sheet_name]


def candidate_fields_for_embedding(
        table: MaterialTable,
        row_index: int,
        available_fields: List[str],
) -> List[str]:
    row = table.data.iloc[row_index]
    return [
        field_name
        for field_name in available_fields
        if not is_missing_value(row[field_name])
    ]


def choose_balanced_embedding_field(
        candidate_fields: List[str],
        column_counts: Dict[str, int],
        secret_key: str,
        mapping_id: str,
        row_index: int,
) -> str:
    min_count = min(column_counts[field_name] for field_name in candidate_fields)
    tied_fields = [
        field_name
        for field_name in candidate_fields
        if column_counts[field_name] == min_count
    ]
    if len(tied_fields) == 1:
        return tied_fields[0]

    message = (
        f"MAPPING_ID_CELL{WATERMARK_DELIMITER}{mapping_id}"
        f"{WATERMARK_DELIMITER}{row_index}"
        f"{WATERMARK_DELIMITER}{WATERMARK_DELIMITER.join(tied_fields)}"
    )
    selector = int(keyed_hash(secret_key, message), 16)
    return tied_fields[selector % len(tied_fields)]


def embed_mapping_id_into_excel(
        input_path: str | Path,
        output_path: str | Path,
        table: MaterialTable,
        mapping_id: str,
        sheet_name: str | int,
        secret_key: str,
) -> Dict[str, Any]:
    encoded_mapping_id = encode_mapping_id_to_zero_width(mapping_id)
    source_rows = table.read_info.get("source_rows", [])
    source_columns = table.read_info.get("source_columns", {})
    available_fields = [
        field_name
        for field_name in table.data.columns
        if field_name in source_columns
           and any(not is_missing_value(value) for value in table.data[field_name])
    ]

    if not available_fields:
        raise ValueError("No cell satisfies the MappingID zero-width embedding condition.")

    workbook = openpyxl.load_workbook(input_path)
    worksheet = worksheet_by_sheet_name(workbook, sheet_name)
    column_counts = {field_name: 0 for field_name in available_fields}
    embedding_records: List[Dict[str, Any]] = []

    for row_index in range(len(table.data)):
        if row_index >= len(source_rows):
            continue

        candidates = candidate_fields_for_embedding(
            table=table,
            row_index=row_index,
            available_fields=available_fields,
        )
        if not candidates:
            continue

        selected_field = choose_balanced_embedding_field(
            candidate_fields=candidates,
            column_counts=column_counts,
            secret_key=secret_key,
            mapping_id=mapping_id,
            row_index=row_index,
        )
        excel_row = int(source_rows[row_index])
        excel_col = int(source_columns[selected_field])
        cell = worksheet.cell(row=excel_row, column=excel_col)
        visible_text = strip_zero_width(cell.value)
        if not visible_text:
            visible_text = strip_zero_width(table.data.iloc[row_index][selected_field])

        cell.value = f"{visible_text}{encoded_mapping_id}"
        column_counts[selected_field] += 1
        embedding_records.append(
            {
                "row_index": row_index,
                "excel_row": excel_row,
                "field": selected_field,
                "excel_col": excel_col,
            }
        )

    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)
    workbook.close()

    nonzero_counts = [count for count in column_counts.values() if count > 0]
    return {
        "watermarked_path": str(output_path),
        "mapping_id": mapping_id,
        "mapping_id_length": len(mapping_id),
        "zero_width_code_length": len(encoded_mapping_id),
        "valid_data_rows": len(table.data),
        "embedded_rows": len(embedding_records),
        "column_counts": column_counts,
        "max_column_count_gap": (
            max(nonzero_counts) - min(nonzero_counts) if nonzero_counts else 0
        ),
        "embedding_records": embedding_records,
    }


def scan_mapping_id_candidates(
        input_path: str | Path,
        sheet_name: str | int = 0,
) -> Dict[str, Any]:
    workbook = openpyxl.load_workbook(input_path, data_only=True)
    worksheet = worksheet_by_sheet_name(workbook, sheet_name)
    candidate_counts: Counter = Counter()
    sequence_count = 0
    decoded_sequence_count = 0

    for row in worksheet.iter_rows():
        for cell in row:
            for sequence in zero_width_sequences(cell.value):
                sequence_count += 1
                mapping_id = decode_mapping_id_from_zero_width(sequence)
                if mapping_id is None:
                    continue
                decoded_sequence_count += 1
                candidate_counts[mapping_id] += 1

    workbook.close()
    return {
        "candidate_counts": candidate_counts,
        "sequence_count": sequence_count,
        "decoded_sequence_count": decoded_sequence_count,
    }


def select_valid_mapping_id_from_candidates(
        candidate_counts: Counter,
        blockchain_path: str | Path,
) -> Dict[str, Any]:
    if not candidate_counts:
        raise ValueError(
            "未从零宽字符中提取到有效 MappingID，无法定位映射文件。"
            "请确认待检测表格保留了零宽字符水印。"
        )

    verification_errors: Dict[str, str] = {}
    for mapping_id, count in sorted(
            candidate_counts.items(),
            key=lambda item: (-item[1], item[0]),
    ):
        record = read_blockchain_record(mapping_id, blockchain_path)
        if record is None:
            verification_errors[mapping_id] = (
                f"已从零宽字符识别到 MappingID={mapping_id}，"
                "但链上存证中没有对应记录，无法找到映射文件。"
            )
            continue

        try:
            mapping_path, actual_hash = verify_mapping_file_against_record(
                record=record,
                blockchain_path=blockchain_path,
            )
        except Exception as exc:
            verification_errors[mapping_id] = f"{type(exc).__name__}: {exc}"
            continue

        return {
            "mapping_id": mapping_id,
            "mapping_id_votes": int(count),
            "blockchain_record": record,
            "mapping_path": str(mapping_path),
            "mapping_file_sha256": actual_hash,
            "verification_errors": verification_errors,
        }

    winner, winner_votes = candidate_counts.most_common(1)[0]
    raise ValueError(
        f"已从零宽字符提取 MappingID 候选，但没有候选通过映射文件完整性校验。"
        f"最高票候选 MappingID={winner}，票数={winner_votes}。"
        f"校验详情：{verification_errors}"
    )


def clear_zero_width_in_material_table(table: MaterialTable) -> MaterialTable:
    def clean_value(value: Any) -> Any:
        if isinstance(value, str):
            return strip_zero_width(value)
        return value

    cleaned = table.data.apply(lambda column: column.map(clean_value))
    return MaterialTable(data=cleaned, read_info=table.read_info)


def generate_zero_watermark(
        input_path: str | Path,
        mapping_path: str | Path,
        user_id: str,
        data_id: str,
        sheet_name: str | int = 0,
        secret_key: str = SECRET_KEY,
        config: WatermarkConfig | None = None,
        watermarked_path: str | Path | None = None,
        blockchain_path: str | Path | None = None,
) -> Dict[str, Any]:
    config = config or WatermarkConfig()
    mapping_path = Path(mapping_path)
    watermarked_path = (
        Path(watermarked_path)
        if watermarked_path is not None
        else default_watermarked_path(input_path)
    )
    blockchain_path = (
        Path(blockchain_path)
        if blockchain_path is not None
        else default_blockchain_path(mapping_path)
    )
    watermark_text, watermark_bits = generate_original_watermark_bits(user_id, data_id)

    table = read_material_table(input_path, sheet_name=sheet_name)
    column_weights_result = analyze_column_weights(table.data, config=config)
    hashed_carriers = prepare_hashed_carriers(
        table=table,
        column_weights_result=column_weights_result,
        config=config,
        secret_key=secret_key,
    )
    mapping_records, mapping_stats = build_mapping_records(
        hashed_carriers=hashed_carriers,
        watermark_bits=watermark_bits,
        config=config,
    )
    blockchain = load_blockchain(blockchain_path)
    mapping_id = generate_unique_mapping_id(
        length=config.mapping_id_length,
        blockchain=blockchain,
    )

    column_class_counts = Counter(
        item["weight_class"]
        for item in column_weights_result["column_weights"].values()
    )

    hash_rule = {
        "algorithm": "HMAC-SHA256",
        "base_index_message_format": "data_type_label || normalized_content || secret_key",
        "cell_hash_message_format": "data_type_label || normalized_content || occurrence_counter_j || secret_key",
        "counter_scope": "same normalized content within the current column",
        "bit_index_rule": "i = (Hash(base_index_message) mod L + occurrence_counter_j) mod L",
    }
    virtual_code_rule = {
        "numeric_datetime": "six-bit constant-weight code per decimal digit/sign/dot",
        "short_text": "utf-8 binary bits per normalized character sequence",
        "long_text": "fixed local tokens, each token encoded as text bits",
        "position_index_base": 0,
    }

    mapping_artifact = {
        "mapping_id": mapping_id,
        "watermark_bit_length": len(watermark_bits),
        "mapping_records": mapping_records,
    }
    save_json(mapping_artifact, mapping_path, compact=True)

    mapping_file_sha256 = sha256_file(mapping_path)
    blockchain_record = write_blockchain_record(
        mapping_id=mapping_id,
        mapping_path=mapping_path,
        mapping_file_sha256=mapping_file_sha256,
        blockchain_path=blockchain_path,
    )
    zero_width_embedding = embed_mapping_id_into_excel(
        input_path=input_path,
        output_path=watermarked_path,
        table=table,
        mapping_id=mapping_id,
        sheet_name=sheet_name,
        secret_key=secret_key,
    )
    stats = {
        "rows": len(table.data),
        "columns": len(table.data.columns),
        "carriers": len(hashed_carriers),
        "mapping_id_length": len(mapping_id),
        "zero_width_embedded_rows": zero_width_embedding["embedded_rows"],
        "zero_width_max_column_count_gap": zero_width_embedding["max_column_count_gap"],
        **mapping_stats,
    }
    metadata_artifact = {
        "version": "watermark_zero_watermark_v1",
        "artifact_type": "generation_metadata",
        "input_path": str(input_path),
        "watermarked_path": str(watermarked_path),
        "mapping_path": str(mapping_path),
        "blockchain_path": str(blockchain_path),
        "sheet_name": sheet_name,
        "mapping_id": mapping_id,
        "watermark": {
            "content_format": "user_id || data_id",
            "delimiter": WATERMARK_DELIMITER,
            "encoding": "utf-8",
            "bit_length": len(watermark_bits),
            "content_sha256": sha256_text(watermark_text),
            "bits_sha256": sha256_text(watermark_bits),
        },
        "hash_rule": hash_rule,
        "virtual_code_rule": virtual_code_rule,
        "zero_width_rule": {
            "ZWC_0": "\\u200c",
            "ZWC_1": "\\u200d",
            "mapping_id_encoding": "utf-8 bits, 0 mapped to ZWC_0 and 1 mapped to ZWC_1",
            "row_rule": "each valid data row embeds one complete MappingID in one selected carrier cell",
            "column_balance_rule": "choose a row candidate from the currently minimum Count[c] columns; break ties by keyed pseudo-random hash",
        },
        "blockchain_record": blockchain_record,
        "mapping_file_sha256": mapping_file_sha256,
        "config": config_to_metadata(config),
        "read_info": table.read_info,
        "column_weight_result": {
            "selected_core_fields": column_weights_result["selected_core_fields"],
            "candidate_fields": column_weights_result["candidate_fields"],
            "alpha_nmi": column_weights_result["alpha_nmi"],
            "alpha_nmi_source": column_weights_result["alpha_nmi_source"],
            "graph_edges": column_weights_result["graph_edges"],
            "connected_components": column_weights_result["connected_components"],
            "component_summary": column_weights_result["component_summary"],
            "column_profile": column_weights_result["column_profile"],
            "nmi_records": column_weights_result["nmi_records"],
            "column_weights": column_weights_result["column_weights"],
            "column_class_counts": column_class_counts,
        },
        "zero_width_embedding": zero_width_embedding,
        "stats": stats,
    }

    return {
        "mapping_id": mapping_id,
        "watermarked_path": str(watermarked_path),
        "mapping_path": str(mapping_path),
        "blockchain_path": str(blockchain_path),
        "mapping_artifact": mapping_artifact,
        "metadata_artifact": metadata_artifact,
        "blockchain_record": blockchain_record,
    }


def watermark_bit_length_from_mapping(artifact: Dict[str, Any]) -> int:
    return int(artifact["watermark_bit_length"])


def parse_mapping_record(record: Any) -> tuple[str, int]:
    if isinstance(record, dict):
        return str(record["cell_hash"]), int(record["position"])
    if isinstance(record, (list, tuple)) and len(record) >= 2:
        return str(record[0]), int(record[1])
    raise ValueError(f"Invalid mapping record: {record!r}")


def mapping_hash_key_length(mapping_records: List[Any]) -> int:
    for record in mapping_records:
        key, _ = parse_mapping_record(record)
        return len(key)
    return 64


def build_mapping_lookup(mapping_records: List[Any]) -> tuple[Dict[str, int], int]:
    lookup: Dict[str, int] = {}
    conflicts = 0

    for record in mapping_records:
        cell_hash, position = parse_mapping_record(record)
        if cell_hash in lookup and lookup[cell_hash] != position:
            conflicts += 1
            continue
        lookup[cell_hash] = position

    return lookup, conflicts


def compare_bit_sequences(extracted_bits: str, expected_bits: str) -> Dict[str, Any]:
    compare_length = min(len(extracted_bits), len(expected_bits))
    if compare_length == 0:
        return {
            "expected_bit_length": len(expected_bits),
            "extracted_bit_length": len(extracted_bits),
            "compared_bits": 0,
            "matched_bits": 0,
            "unknown_bits": extracted_bits.count("?"),
            "bit_accuracy": 0.0,
            "length_match": len(extracted_bits) == len(expected_bits),
        }

    matched_bits = sum(
        1
        for index in range(compare_length)
        if extracted_bits[index] == expected_bits[index]
    )
    return {
        "expected_bit_length": len(expected_bits),
        "extracted_bit_length": len(extracted_bits),
        "compared_bits": compare_length,
        "matched_bits": matched_bits,
        "unknown_bits": extracted_bits.count("?"),
        "bit_accuracy": matched_bits / compare_length,
        "length_match": len(extracted_bits) == len(expected_bits),
    }


def extract_zero_watermark(
        input_path: str | Path,
        blockchain_path: str | Path,
        mapping_id: str | None = None,
        sheet_name: str | int = 0,
        secret_key: str = SECRET_KEY,
        expected_user_id: str | None = None,
        expected_data_id: str | None = None,
        config: WatermarkConfig | None = None,
) -> Dict[str, Any]:
    blockchain_path = Path(blockchain_path)
    if not blockchain_path.exists():
        raise FileNotFoundError(f"链上存证文件不存在：{blockchain_path}")

    # Two MappingID acquisition modes:
    # 1) mapping_id is None: automatically recover MappingID from zero-width characters.
    # 2) mapping_id is provided: bypass zero-width-character scanning and retrieve the
    #    corresponding mapping artifact directly from the trusted registry.
    if mapping_id is None:
        mapping_id_scan = scan_mapping_id_candidates(
            input_path=input_path,
            sheet_name=sheet_name,
        )
        mapping_id_result = select_valid_mapping_id_from_candidates(
            candidate_counts=mapping_id_scan["candidate_counts"],
            blockchain_path=blockchain_path,
        )
        mapping_id_source = "zero_width"
    else:
        mapping_id = str(mapping_id).strip()
        if not mapping_id:
            raise ValueError("--mapping-id cannot be empty.")

        record = read_blockchain_record(
            mapping_id=mapping_id,
            blockchain_path=blockchain_path,
        )
        if record is None:
            raise ValueError(
                f"MappingID={mapping_id} does not exist in the trusted registry."
            )

        mapping_path, actual_hash = verify_mapping_file_against_record(
            record=record,
            blockchain_path=blockchain_path,
        )
        mapping_id_scan = {
            "candidate_counts": Counter(),
            "sequence_count": 0,
            "decoded_sequence_count": 0,
        }
        mapping_id_result = {
            "mapping_id": mapping_id,
            "mapping_id_votes": 0,
            "blockchain_record": record,
            "mapping_path": str(mapping_path),
            "mapping_file_sha256": actual_hash,
            "verification_errors": {},
        }
        mapping_id_source = "provided"

    mapping_path = mapping_id_result["mapping_path"]
    artifact = load_json(mapping_path)

    artifact_mapping_id = artifact.get("mapping_id")
    if artifact_mapping_id is not None and str(artifact_mapping_id) != mapping_id_result["mapping_id"]:
        raise ValueError(
            "MappingID mismatch between the trusted registry and mapping artifact: "
            f"registry={mapping_id_result['mapping_id']}, artifact={artifact_mapping_id}."
        )

    config = config or WatermarkConfig()

    watermark_bit_length = watermark_bit_length_from_mapping(artifact)
    mapping_records = artifact["mapping_records"]
    hash_key_length = mapping_hash_key_length(mapping_records)
    mapping_lookup, mapping_conflicts = build_mapping_lookup(mapping_records)

    table = clear_zero_width_in_material_table(
        read_material_table(input_path, sheet_name=sheet_name)
    )
    column_weights_result = analyze_column_weights(table.data, config=config)
    hashed_carriers = prepare_hashed_carriers(
        table=table,
        column_weights_result=column_weights_result,
        config=config,
        secret_key=secret_key,
    )

    zero_scores = [0.0] * watermark_bit_length
    one_scores = [0.0] * watermark_bit_length
    vote_counts = [0] * watermark_bit_length
    matched_hashes = 0
    valid_votes = 0
    skipped_position_out_of_range = 0
    skipped_invalid_bit = 0

    weights_by_field = column_weights_result["column_weights"]
    for carrier in hashed_carriers:
        hash_key = carrier["cell_hash"][:hash_key_length]
        position = mapping_lookup.get(hash_key)
        if position is None:
            continue

        matched_hashes += 1
        virtual_code = carrier["virtual_code"]
        if position < 0 or position >= len(virtual_code):
            skipped_position_out_of_range += 1
            continue

        candidate_bit = virtual_code[position]
        if candidate_bit not in {"0", "1"}:
            skipped_invalid_bit += 1
            continue

        bit_index = assigned_watermark_bit_index(carrier, watermark_bit_length)
        weight = float(weights_by_field[carrier["field"]]["vote_weight"])
        if candidate_bit == "0":
            zero_scores[bit_index] += weight
        else:
            one_scores[bit_index] += weight
        vote_counts[bit_index] += 1
        valid_votes += 1

    extracted_bits_list: List[str] = []
    ties = 0
    missing_bits = 0
    bit_score_summary: List[Dict[str, Any]] = []

    for bit_index in range(watermark_bit_length):
        zero_score = zero_scores[bit_index]
        one_score = one_scores[bit_index]
        if zero_score > one_score:
            bit = "0"
        elif one_score > zero_score:
            bit = "1"
        else:
            bit = "?"
            if vote_counts[bit_index] == 0:
                missing_bits += 1
            else:
                ties += 1

        extracted_bits_list.append(bit)
        bit_score_summary.append(
            {
                "bit_index": bit_index,
                "zero_score": zero_score,
                "one_score": one_score,
                "votes": vote_counts[bit_index],
                "decision": bit,
            }
        )

    extracted_bits = "".join(extracted_bits_list)
    result = {
        "input_path": str(input_path),
        "mapping_path": str(mapping_path),
        "blockchain_path": str(blockchain_path),
        "mapping_id": mapping_id_result["mapping_id"],
        "mapping_id_source": mapping_id_source,
        "sheet_name": sheet_name,
        "watermark_bit_length": watermark_bit_length,
        "extracted_bits": extracted_bits,
        "extracted_watermark_text": bits_to_text(extracted_bits),
        "stats": {
            "rows": len(table.data),
            "columns": len(table.data.columns),
            "carriers": len(hashed_carriers),
            "mapping_records": len(artifact["mapping_records"]),
            "unique_mapping_hashes": len(mapping_lookup),
            "hash_key_length": hash_key_length,
            "mapping_conflicts": mapping_conflicts,
            "matched_hashes": matched_hashes,
            "valid_votes": valid_votes,
            "covered_bits": sum(1 for count in vote_counts if count > 0),
            "missing_bits": missing_bits,
            "tied_bits": ties,
            "skipped_position_out_of_range": skipped_position_out_of_range,
            "skipped_invalid_bit": skipped_invalid_bit,
            "mapping_id_candidate_count": (
                len(mapping_id_scan["candidate_counts"])
            ),
            "mapping_id_sequence_count": (
                mapping_id_scan["sequence_count"]
            ),
            "mapping_id_decoded_sequence_count": (
                mapping_id_scan["decoded_sequence_count"]
            ),
            "mapping_id_votes": (
                mapping_id_result["mapping_id_votes"]
            ),
        },
        "mapping_id_candidates": mapping_id_scan["candidate_counts"],
        "blockchain_record": mapping_id_result["blockchain_record"],
        "mapping_file_sha256": mapping_id_result["mapping_file_sha256"],
        "column_weight_result": {
            "selected_core_fields": column_weights_result["selected_core_fields"],
            "candidate_fields": column_weights_result["candidate_fields"],
            "alpha_nmi": column_weights_result["alpha_nmi"],
            "alpha_nmi_source": column_weights_result["alpha_nmi_source"],
            "graph_edges": column_weights_result["graph_edges"],
            "connected_components": column_weights_result["connected_components"],
            "component_summary": column_weights_result["component_summary"],
            "column_profile": column_weights_result["column_profile"],
            "nmi_records": column_weights_result["nmi_records"],
            "column_weights": column_weights_result["column_weights"],
        },
        "bit_score_summary": bit_score_summary,
    }

    if expected_user_id is not None and expected_data_id is not None:
        expected_text, expected_bits = generate_original_watermark_bits(
            expected_user_id,
            expected_data_id,
        )
        result["expected_watermark_text"] = expected_text
        result["comparison"] = compare_bit_sequences(extracted_bits, expected_bits)

    return to_jsonable(result)


def parse_sheet(value: str) -> str | int:
    return int(value) if value.isdigit() else value


def build_config_from_args(args: argparse.Namespace) -> WatermarkConfig:
    return WatermarkConfig(
        high_missing_ratio=args.high_missing_ratio,
        max_unique_ratio=args.max_unique_ratio,
        nmi_threshold=args.nmi_threshold,
        numeric_nmi_bins=args.numeric_nmi_bins,
        numeric_precision=args.numeric_precision,
        long_text_threshold=args.long_text_threshold,
        long_text_token_size=args.long_text_token_size,
        core_column_weight=args.core_column_weight,
        secondary_column_weight=args.secondary_column_weight,
        low_information_column_weight=args.low_information_column_weight,
        hash_prefix_hex_length=args.hash_prefix_hex_length,
        max_records_per_bit=args.max_records_per_bit,
        mapping_id_length=args.mapping_id_length,
    )


def add_config_arguments(parser: argparse.ArgumentParser) -> None:
    parser.add_argument("--high-missing-ratio", type=float, default=0.50)
    parser.add_argument("--max-unique-ratio", type=float, default=0.20)
    parser.add_argument("--nmi-threshold", type=float, default=DEFAULT_NMI_THRESHOLD)
    parser.add_argument("--numeric-nmi-bins", type=int, default=10)
    parser.add_argument("--numeric-precision", type=int, default=6)
    parser.add_argument("--long-text-threshold", type=int, default=64)
    parser.add_argument("--long-text-token-size", type=int, default=4)
    parser.add_argument("--core-column-weight", type=float, default=3.0)
    parser.add_argument("--secondary-column-weight", type=float, default=1.0)
    parser.add_argument("--low-information-column-weight", type=float, default=0.25)
    parser.add_argument(
        "--hash-prefix-hex-length",
        type=int,
        default=64,
        help="stored HMAC length in hex characters; 64 records the complete Hashcell",
    )
    parser.add_argument(
        "--max-records-per-bit",
        type=int,
        default=None,
        help="optional cap for mapping records retained for each watermark bit",
    )
    parser.add_argument(
        "--mapping-id-length",
        type=int,
        default=8,
        help="length N of the random MappingID written with zero-width characters",
    )


def config_arguments_overridden(args: argparse.Namespace) -> bool:
    defaults = WatermarkConfig()
    names = (
        "high_missing_ratio",
        "max_unique_ratio",
        "nmi_threshold",
        "numeric_nmi_bins",
        "numeric_precision",
        "long_text_threshold",
        "long_text_token_size",
        "core_column_weight",
        "secondary_column_weight",
        "low_information_column_weight",
        "hash_prefix_hex_length",
        "max_records_per_bit",
        "mapping_id_length",
    )
    return any(getattr(args, name) != getattr(defaults, name) for name in names)


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Watermark 8 zero-watermark mapping generation and extraction."
    )
    subparsers = parser.add_subparsers(dest="command", required=True)

    embed_parser = subparsers.add_parser("embed", help="generate a zero-watermark mapping")
    embed_parser.add_argument("input", help="input Excel file")
    embed_parser.add_argument("user_id", help="user identifier")
    embed_parser.add_argument("data_id", help="data identifier")
    embed_parser.add_argument(
        "--mapping",
        default=None,
        help=(
            "output zero-watermark JSON file; default is "
            "<input_stem>_<user_id>_<data_id>_mapping.json next to the input file"
        ),
    )
    embed_parser.add_argument("--sheet", default="0", help="sheet name or zero-based index")
    embed_parser.add_argument("--secret-key", default=SECRET_KEY)
    embed_parser.add_argument(
        "--watermarked",
        default=None,
        help="output Excel file containing the zero-width MappingID",
    )
    embed_parser.add_argument(
        "--evidence",
        default=None,
        help="local evidence JSON file; default is evidence.json next to mapping",
    )
    add_config_arguments(embed_parser)

    extract_parser = subparsers.add_parser(
        "extract",
        help="extract a watermark by zero-width or explicitly provided MappingID",
    )
    extract_parser.add_argument("input", help="input Excel file to check")
    extract_parser.add_argument(
        "--evidence",
        required=True,
        help="local evidence JSON file used to locate and verify the mapping file",
    )
    extract_parser.add_argument(
        "--mapping-id",
        default=None,
        help=(
            "optional MappingID supplied by the trusted distribution registry; "
            "when provided, zero-width MappingID scanning is skipped"
        ),
    )
    extract_parser.add_argument("--sheet", default="0", help="sheet name or zero-based index")
    extract_parser.add_argument("--secret-key", default=SECRET_KEY)
    extract_parser.add_argument("--user-id", default=None, help="optional expected user identifier")
    extract_parser.add_argument("--data-id", default=None, help="optional expected data identifier")
    extract_parser.add_argument("--report", default=None, help="optional extraction report JSON file")
    add_config_arguments(extract_parser)

    return parser


def main(argv: List[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    config = build_config_from_args(args)

    if args.command == "embed":
        mapping_path = args.mapping or default_mapping_path(
            args.input,
            args.user_id,
            args.data_id,
        )
        generation = generate_zero_watermark(
            input_path=args.input,
            mapping_path=mapping_path,
            user_id=args.user_id,
            data_id=args.data_id,
            sheet_name=parse_sheet(args.sheet),
            secret_key=args.secret_key,
            config=config,
            watermarked_path=args.watermarked,
            blockchain_path=args.evidence,
        )
        mapping_artifact = generation["mapping_artifact"]
        metadata_artifact = generation["metadata_artifact"]
        summary = {
            "mapping_id": generation["mapping_id"],
            "watermarked": generation["watermarked_path"],
            "mapping": generation["mapping_path"],
            "evidence": generation["blockchain_path"],
            "watermark_bit_length": mapping_artifact["watermark_bit_length"],
            "mapping_records": metadata_artifact["stats"]["mapping_records"],
            "covered_watermark_bits": metadata_artifact["stats"]["covered_watermark_bits"],
            "zero_width_embedded_rows": metadata_artifact["stats"]["zero_width_embedded_rows"],
            "selected_core_fields": metadata_artifact["column_weight_result"]["selected_core_fields"],
        }
        print(json.dumps(to_jsonable(summary), ensure_ascii=False, indent=2))
        return 0

    if args.command == "extract":
        extract_config = build_config_from_args(args) if config_arguments_overridden(args) else None
        try:
            result = extract_zero_watermark(
                input_path=args.input,
                blockchain_path=args.evidence,
                mapping_id=args.mapping_id,
                sheet_name=parse_sheet(args.sheet),
                secret_key=args.secret_key,
                expected_user_id=args.user_id,
                expected_data_id=args.data_id,
                config=extract_config,
            )
        except Exception as exc:
            error_result = {
                "status": "failed",
                "message": str(exc),
                "error_type": type(exc).__name__,
            }
            if args.report:
                save_json(error_result, args.report)
            print(json.dumps(to_jsonable(error_result), ensure_ascii=False, indent=2))
            return 1

        if args.report:
            save_json(result, args.report)

        summary = {
            "mapping_id": result["mapping_id"],
            "mapping_id_source": result["mapping_id_source"],
            "extracted_watermark_text": result["extracted_watermark_text"],
            "covered_bits": result["stats"]["covered_bits"],
            "valid_votes": result["stats"]["valid_votes"],
            "mapping_id_votes": result["stats"]["mapping_id_votes"],
            "missing_bits": result["stats"]["missing_bits"],
            "tied_bits": result["stats"]["tied_bits"],
        }
        if "comparison" in result:
            summary["comparison"] = result["comparison"]
        print(json.dumps(to_jsonable(summary), ensure_ascii=False, indent=2))
        return 0

    parser.error("Unknown command.")
    return 2


if __name__ == "__main__":
    raise SystemExit(main())
