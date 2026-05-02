import re
from pathlib import Path
from copy import copy

import numpy as np
import openpyxl
import pandas as pd
from openpyxl.formula.translate import Translator

PROJECT_ROOT = Path(__file__).resolve().parents[1]
TEMPLATE_PATH = Path("/srv/projects-dub-removal/template/Final MASTER Dashboard для ПМ 2026.02.19.xlsx")

HEADER_ROW = 8
PANDAS_HEADER = 7
DATA_START_ROW = 9

def normalize_str(x):
    if x is None or (isinstance(x, float) and np.isnan(x)):
        return None
    s = str(x).strip()
    s = re.sub(r"\s+", " ", s)
    return s if s else None


def format_bin(x):
    if pd.isna(x):
        return None

    if isinstance(x, float):
        x = format(x, '.0f')

    s = str(x).strip()
    s = re.sub(r"\D", "", s)

    if not s:
        return None

    if len(s) < 12:
        s = s.zfill(12)

    return s


def match_from_ref(value, ref_values):
    if value is None:
        return None
    val_norm = str(value).strip().lower()
    for ref in ref_values:
        if str(ref).strip().lower() == val_norm:
            return ref
    return None


def load_ref_dicts(xlsx_path: Path) -> dict:
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    ws = wb["Справочники"]

    def col_values(c: int):
        out = []
        for r in range(1, ws.max_row + 1):
            v = ws.cell(r, c).value
            if v is None:
                continue
            if isinstance(v, str) and not v.strip():
                continue
            out.append(v)
        return out

    industry = set(map(lambda v: str(v).strip(), col_values(1)))

    status_raw = col_values(4)
    status_can = col_values(5)
    status_map = {}
    for a, b in zip(status_raw, status_can):
        if a is None or b is None:
            continue
        status_map[str(a).strip()] = str(b).strip()

    prob_raw = col_values(8)
    prob_can = col_values(9)
    prob_map = {}
    for a, b in zip(prob_raw, prob_can):
        if a is None or b is None:
            continue
        prob_map[str(a).strip()] = str(b).strip()

    expected_date = set(map(lambda v: str(v).strip(), col_values(12)))
    prob_values = set(col_values(14))

    regions = set(map(lambda v: str(v).strip(), col_values(16)))
    yesno = set(map(lambda v: str(v).strip(), col_values(19)))
    instruments = set(map(lambda v: str(v).strip(), col_values(25)))
    proc_levels = set(map(lambda v: str(v).strip(), col_values(28)))

    return {
        "industry": industry,
        "status_map": status_map,
        "prob_map": prob_map,
        "expected_date": expected_date,
        "prob_values": prob_values,
        "regions": regions,
        "yesno": yesno,
        "instruments": instruments,
        "proc_levels": proc_levels,
    }


def drop_totals_and_empty(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    if " ДО" in df.columns and "ДО" not in df.columns:
        df = df.rename(columns={" ДО": "ДО"})

    borrower_col = None
    for cand in ["Заемщик", "Заемщик ", "Заемщик"]:
        if cand in df.columns:
            borrower_col = cand
            break

    if borrower_col:
        mask = df[borrower_col].astype(str).str.contains("ИТОГО", case=False, na=False)
        df = df[~mask]

    pn = "Наименование проекта / программы"
    if pn in df.columns:
        df = df[~df[pn].isna()]

    return df.reset_index(drop=True)


def clean_and_validate(df: pd.DataFrame, refs: dict, source_name: str):
    df = df.copy()
    df["__source__"] = source_name
    df.columns = [str(c).strip() for c in df.columns]
    if " ДО" in df.columns and "ДО" not in df.columns:
        df = df.rename(columns={" ДО": "ДО"})

    errors = [[] for _ in range(len(df))]

    if "БИН" in df.columns:
        df["БИН"] = df["БИН"].apply(format_bin)
        for i, v in enumerate(df["БИН"].tolist()):
            if v is None:
                errors[i].append("БИН пустой/не распознан")
            elif len(v) != 12:
                errors[i].append("БИН не 12 цифр")

    col_ind = "Отрасль (по шаблону)"
    if col_ind in df.columns:
        df[col_ind] = df[col_ind].apply(normalize_str)
        for i, v in enumerate(df[col_ind].tolist()):
            if v and v not in refs["industry"]:
                errors[i].append(f"Отрасль не в справочнике: {v}")

    if "Области" in df.columns:
        df["Области"] = df["Области"].apply(normalize_str)
        for i, v in enumerate(df["Области"].tolist()):
            if v:
                matched = match_from_ref(v, refs["regions"])
                if matched:
                    df.at[i, "Области"] = matched
                else:
                    errors[i].append(f"Область не в справочнике: {v}")

    col_status = "Статус по проекту (по шаблону)"
    if col_status in df.columns:
        df[col_status] = df[col_status].apply(normalize_str)
        mp = refs["status_map"]
        for i, v in enumerate(df[col_status].tolist()):
            if not v:
                continue
            if v in mp:
                df.at[i, col_status] = mp[v]
            else:
                errors[i].append(f"Статус проекта не в справочнике: {v}")

    col_prob = "Статус вероятности одобрения"
    if col_prob in df.columns:
        df[col_prob] = df[col_prob].apply(normalize_str)
        mp = refs["prob_map"]
        for i, v in enumerate(df[col_prob].tolist()):
            if not v:
                continue
            if v in mp:
                df.at[i, col_prob] = mp[v]
                continue
            vv = v.replace("%", "")
            try:
                f = float(vv)
                if f > 1:
                    f = f / 100.0
                if f in refs["prob_values"]:
                    df.at[i, col_prob] = f
                else:
                    errors[i].append(f"Статус вероятности не в справочнике: {v}")
            except Exception:
                errors[i].append(f"Статус вероятности не в справочнике: {v}")

    col_date = "Ожидаемая дата подписания СОКЛ / иных документов подтверждеющих фин-е"
    if col_date in df.columns:
        df[col_date] = df[col_date].apply(normalize_str)
        for i, v in enumerate(df[col_date].tolist()):
            if not v:
                continue
            if re.match(r"^\d{4}-\d{2}-\d{2}$", v) or re.match(r"^\d{2}\.\d{2}\.\d{4}$", v):
                continue
            if v not in refs["expected_date"]:
                errors[i].append(f"Ожидаемая дата не в справочнике: {v}")

    col_fin = "Полностью профинансированные в 2025"
    if col_fin in df.columns:
        df[col_fin] = df[col_fin].apply(normalize_str)
        for i, v in enumerate(df[col_fin].tolist()):
            if v and v not in refs["yesno"]:
                errors[i].append(f"Полностью профин. 2025 не в справочнике: {v}")

    col_inst = "Финансовый инструмент (выбрать из списка)"
    if col_inst in df.columns:
        df[col_inst] = df[col_inst].apply(normalize_str)
        for i, v in enumerate(df[col_inst].tolist()):
            if v and v not in refs["instruments"]:
                errors[i].append(f"Финансовый инструмент не в справочнике: {v}")

    col_proc = "Уровень передела по основной продукции предприятия согласно РЭЦ* (выбрать из списка)"
    if col_proc in df.columns:
        df[col_proc] = df[col_proc].apply(normalize_str)
        for i, v in enumerate(df[col_proc].tolist()):
            if v and v not in refs["proc_levels"]:
                errors[i].append(f"Уровень передела не в справочнике: {v}")

    df["__errors__"] = ["; ".join(e) if e else "" for e in errors]
    bad = df[df["__errors__"] != ""].copy()
    good = df[df["__errors__"] == ""].copy()
    return good, bad


def write_to_template_keep_formulas(
    output_path: Path,
    df_clean: pd.DataFrame,
    extra_headers: list[str] | None = None,
    keep_totals: bool = True,
):
    if not TEMPLATE_PATH.exists():
        raise FileNotFoundError(f"Template not found: {TEMPLATE_PATH}")

    wb = openpyxl.load_workbook(TEMPLATE_PATH)
    ws = wb["Перечень"]

    raw_headers = [ws.cell(HEADER_ROW, c).value for c in range(1, ws.max_column + 1)]
    last_col = max(i for i, v in enumerate(raw_headers, start=1) if v not in (None, ""))
    tmpl_headers = [str(v).strip() for v in raw_headers[:last_col]]
    last_existing_col = last_col

    extra_headers = extra_headers or []
    if extra_headers:
        header_style_cell = ws.cell(HEADER_ROW, last_existing_col)
        base_style_cell = ws.cell(DATA_START_ROW, last_existing_col)

        for i, h in enumerate(extra_headers, start=1):
            col_idx = last_existing_col + i
            hc = ws.cell(HEADER_ROW, col_idx)
            hc.value = h

            hc._style = header_style_cell._style
            hc.number_format = header_style_cell.number_format
            hc.font = copy(header_style_cell.font) if header_style_cell.font else None
            hc.border = copy(header_style_cell.border) if header_style_cell.border else None
            hc.fill = copy(header_style_cell.fill) if header_style_cell.fill else None
            hc.alignment = copy(header_style_cell.alignment) if header_style_cell.alignment else None
            hc.protection = copy(header_style_cell.protection) if header_style_cell.protection else None

            bc = ws.cell(DATA_START_ROW, col_idx)
            bc._style = base_style_cell._style
            bc.number_format = base_style_cell.number_format
            bc.font = copy(base_style_cell.font) if base_style_cell.font else None
            bc.border = copy(base_style_cell.border) if base_style_cell.border else None
            bc.fill = copy(base_style_cell.fill) if base_style_cell.fill else None
            bc.alignment = copy(base_style_cell.alignment) if base_style_cell.alignment else None
            bc.protection = copy(base_style_cell.protection) if base_style_cell.protection else None

        tmpl_headers = tmpl_headers + extra_headers
        last_col = last_existing_col + len(extra_headers)

    df = df_clean.copy()
    df.columns = [str(c).strip() for c in df.columns]
    if " ДО" in df.columns and "ДО" not in df.columns:
        df = df.rename(columns={" ДО": "ДО"})

    input_cols = [c for c in tmpl_headers if c in df.columns]

    for c in tmpl_headers:
        if c not in df.columns:
            df[c] = np.nan
    df = df[tmpl_headers]

    n = len(df)

    totals_row = None
    if keep_totals:
        for r in range(DATA_START_ROW, ws.max_row + 1):
            for c in range(1, last_existing_col + 1):
                v = ws.cell(r, c).value
                if isinstance(v, str) and "ИТОГ" in v.upper():
                    totals_row = r
                    break
            if totals_row is not None:
                break

    totals_snapshot = None
    if totals_row is not None:
        totals_snapshot = []
        for col_idx in range(1, last_col + 1):
            cc = ws.cell(totals_row, col_idx)
            totals_snapshot.append((
                cc.value,
                cc._style,
                cc.number_format,
                cc.font,
                cc.border,
                cc.fill,
                cc.alignment,
                cc.protection,
            ))

    target_totals_row = DATA_START_ROW + n if n > 0 else (totals_row or (DATA_START_ROW + 1))

    if totals_row is not None and target_totals_row > totals_row:
        ws.insert_rows(totals_row, amount=(target_totals_row - totals_row))
        totals_row = target_totals_row

    if totals_row is not None and totals_snapshot is not None:
        for col_idx, tpl in enumerate(totals_snapshot, start=1):
            val, _style, nf, font, border, fill, align, prot = tpl
            cc = ws.cell(totals_row, col_idx)
            cc.value = val
            cc._style = _style
            cc.number_format = nf
            cc.font = copy(font) if font else None
            cc.border = copy(border) if border else None
            cc.fill = copy(fill) if fill else None
            cc.alignment = copy(align) if align else None
            cc.protection = copy(prot) if prot else None

    base_row = DATA_START_ROW

    base_formulas = {}
    for col_idx in range(1, last_col + 1):
        cell = ws.cell(base_row, col_idx)
        if isinstance(cell.value, str) and cell.value.startswith("="):
            base_formulas[col_idx] = cell.value

    input_col_indexes = [tmpl_headers.index(c) + 1 for c in input_cols]
    for r in range(DATA_START_ROW, ws.max_row + 1):
        if totals_row is not None and r >= totals_row:
            break
        for col_idx in input_col_indexes:
            cell = ws.cell(r, col_idx)
            if not (isinstance(cell.value, str) and cell.value.startswith("=")):
                cell.value = None

    for i in range(n):
        r = DATA_START_ROW + i

        for col_idx in range(1, last_col + 1):
            base_cell = ws.cell(base_row, col_idx)
            cell = ws.cell(r, col_idx)
            cell._style = base_cell._style
            cell.number_format = base_cell.number_format
            cell.font = copy(base_cell.font) if base_cell.font else None
            cell.border = copy(base_cell.border) if base_cell.border else None
            cell.fill = copy(base_cell.fill) if base_cell.fill else None
            cell.alignment = copy(base_cell.alignment) if base_cell.alignment else None
            cell.protection = copy(base_cell.protection) if base_cell.protection else None

        for col_idx, base_f in base_formulas.items():
            cell = ws.cell(r, col_idx)
            if not (isinstance(cell.value, str) and cell.value.startswith("=")):
                cell.value = Translator(
                    base_f, origin=ws.cell(base_row, col_idx).coordinate
                ).translate_formula(ws.cell(r, col_idx).coordinate)

        row_vals = df.iloc[i].to_dict()
        for col_name in input_cols:
            col_idx = tmpl_headers.index(col_name) + 1
            val = row_vals.get(col_name, None)
            if isinstance(val, float) and np.isnan(val):
                val = None
            ws.cell(r, col_idx).value = val

    if keep_totals and totals_row is not None and n > 0:
        first = DATA_START_ROW
        last = DATA_START_ROW + n - 1

        def fix_subtotal_range(formula: str) -> str:
            pattern = rf"(?P<col>[A-Z]{{1,3}}){first}:(?P=col){first}"
            return re.sub(pattern, lambda m: f"{m.group('col')}{first}:{m.group('col')}{last}", formula)

        for c in range(1, last_existing_col + 1):
            cell = ws.cell(totals_row, c)
            if isinstance(cell.value, str) and cell.value.startswith("=SUBTOTAL"):
                cell.value = fix_subtotal_range(cell.value)

    wb.save(output_path)


def main(input_dir: str, out_final: str, out_garbage: str):
    input_dir = Path(input_dir)

    if not TEMPLATE_PATH.exists():
        raise SystemExit(f"Шаблон не найден: {TEMPLATE_PATH}")

    files = sorted(input_dir.glob("*.xlsx"))
    if not files:
        raise SystemExit("Не найдено .xlsx файлов во входной папке")

    all_good = []
    all_bad = []

    for f in files:
        refs = load_ref_dicts(f)
        df = pd.read_excel(
            f,
            sheet_name="Перечень",
            header=PANDAS_HEADER,
            dtype={"БИН": str}
        )
        df = drop_totals_and_empty(df)
        good, bad = clean_and_validate(df, refs, source_name=f.name)
        all_good.append(good)
        all_bad.append(bad)

    good_all = pd.concat(all_good, ignore_index=True) if all_good else pd.DataFrame()
    bad_all = pd.concat(all_bad, ignore_index=True) if all_bad else pd.DataFrame()

    if not good_all.empty:
        dedupe_cols = [c for c in good_all.columns if c not in ("__source__", "__errors__")]
        tmp = good_all.copy()
        tmp[dedupe_cols] = tmp[dedupe_cols].replace({np.nan: None})
        dup_mask = tmp.duplicated(subset=dedupe_cols, keep="first")
        dup_rows = good_all.loc[dup_mask].copy()
        if not dup_rows.empty:
            dup_rows["__errors__"] = "Дубликат по всем полям"
            bad_all = pd.concat([bad_all, dup_rows], ignore_index=True)
        good_all = good_all.loc[~dup_mask].copy()

    write_to_template_keep_formulas(Path(out_final), good_all)

    if not bad_all.empty:
        bad_all = bad_all.copy()
        bad_all["sourse"] = bad_all.get("__source__", "")
        bad_all["error"] = bad_all.get("__errors__", "")
    else:
        bad_all = pd.DataFrame()

    write_to_template_keep_formulas(
        Path(out_garbage),
        bad_all,
        extra_headers=["sourse", "error"],
        keep_totals=False,
    )


def process_folder(input_dir: Path, out_final: Path, out_garbage: Path) -> None:
    main(
        input_dir=str(input_dir),
        out_final=str(out_final),
        out_garbage=str(out_garbage),
    )