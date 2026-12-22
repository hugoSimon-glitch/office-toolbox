"""
敏感資料匿名化工具 (Data Masking) — 安全同 Claude / Antigravity 協作
將 Excel / CSV 指定欄位嘅真實值（如公司名、供應商、員工名、戶口）轉成一致性代號
（例如 Vendor_001, Vendor_002），同時將對照表只留喺本地（_mapping_LOCAL_ONLY.xlsx）。
"""
from pathlib import Path
import pandas as pd


def mask_table_file(src_path: Path, out_dir: Path, columns: list[str], prefix: str = "MASK") -> dict:
    if not src_path.exists():
        return {"ok": False, "error": f"搵唔到檔案：{src_path.name}"}

    out_dir.mkdir(parents=True, exist_ok=True)
    suffix = src_path.suffix.lower()
    if suffix == ".csv":
        df = pd.read_csv(src_path)
    elif suffix in (".xlsx", ".xls", ".xlsm"):
        df = pd.read_excel(src_path)
    else:
        return {"ok": False, "error": "只支援 .xlsx / .xls / .csv 檔案"}

    target_cols = [c.strip() for c in columns if c.strip() and c.strip() in df.columns]
    if not target_cols:
        return {
            "ok": False,
            "error": f"搵唔到指定欄位。檔案現有欄位：{', '.join(str(c) for c in df.columns)}",
        }

    masked = df.copy()
    mapping_rows = []
    for col in target_cols:
        col_prefix = f"{prefix}_{col}" if prefix else col
        seen = {}
        new_vals = []
        for val in masked[col]:
            if pd.isna(val) or str(val).strip() == "":
                new_vals.append(val)
                continue
            key = str(val).strip()
            if key not in seen:
                token = f"{col_prefix}_{len(seen) + 1:03d}"
                seen[key] = token
                mapping_rows.append({"欄位": col, "真實值 (勿外傳)": key, "匿名代號": token})
            new_vals.append(seen[key])
        masked[col] = new_vals

    masked_name = f"{src_path.stem}_masked.xlsx"
    map_name = f"{src_path.stem}_mapping_LOCAL_ONLY.xlsx"
    masked_path = out_dir / masked_name
    map_path = out_dir / map_name

    masked.to_excel(masked_path, index=False, engine="openpyxl")
    pd.DataFrame(mapping_rows).to_excel(map_path, index=False, engine="openpyxl")

    return {
        "ok": True,
        "masked_file": masked_name,
        "mapping_file": map_name,
        "masked_columns": target_cols,
        "unique_tokens": len(mapping_rows),
        "rows": len(df),
    }
