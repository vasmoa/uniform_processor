import pandas as pd
from sizing import get_male_size, get_female_size, get_t_shirt


def compute_size(row) -> int | None:
    fn = get_female_size if row["เพศ"] == "หญิง" else get_male_size
    size = fn(row["เอว"], row["สูง"])
    return int(size) if size else None


def compute_t_shirt(row) -> str:
    if pd.isna(row["เอว"]) or pd.isna(row["อก"]):
        return "N/A"
    result = get_t_shirt(row["เอว"], row["อก"])
    if result is None:
        return "N/A"
    return result + "(ญ)" if row["เพศ"] == "หญิง" else result


def compute_belt(row) -> float | str:
    if pd.isna(row["เอว"]) or not isinstance(row["เอว"], (int, float)):
        return "N/A"
    return row["เอว"] + 10


def concat_size(row) -> str:
    if pd.isna(row["ยาว"]) or pd.isna(row["เอว"]):
        return "N/A"
    base = f"{int(row['เอว'])}-{int(row['ยาว'])}"
    return base + "(หญิง)" if row["เพศ"] == "หญิง" else base


def fix_name(name, width: int = 15) -> str:
    s = str(name)
    return s[:width].ljust(width, "…") if len(s) > width else s.ljust(width)
