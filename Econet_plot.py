import csv
import io
import itertools
import re
import openpyxl
import pandas as pd
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import streamlit as st

st.set_page_config(layout="wide", page_title="Econet DataScope Analyzer")
st.title("Econet Pro Data Analyzer")


def _decode_csv_bytes(file_bytes: bytes) -> str:
    try:
        return file_bytes.decode("utf-8-sig")
    except UnicodeDecodeError:
        return file_bytes.decode("cp1252", errors="replace")


def _dedupe_columns(cols: list[str]) -> list[str]:
    seen = {}
    out = []
    for i, c in enumerate(cols):
        name = re.sub(r"\s+", " ", str(c).strip()) or f"Column_{i + 1}"
        if name in seen:
            seen[name] += 1
            out.append(f"{name}_{seen[name]}")
        else:
            seen[name] = 0
            out.append(name)
    return out


def _cell_str(val) -> str:
    return "" if val is None else str(val).strip()


def _detect_format_from_preview(preview: list[list]) -> tuple[str, list[str], int, set[int]]:
    """
    Inspects first <=15 rows and returns:
    (detected_format, col_names, data_start_idx, skip_row_indices)
    """
    if not preview:
        return "Empty File", [], 0, set()

    # 1. Check for UL Data (LabVIEW HMI / Calibration File / Unit > / Class/Unit Selectors >)
    preview_text = " ".join(" ".join(_cell_str(c) for c in r) for r in preview[:10]).lower()
    is_ul_format = any(
        marker in preview_text
        for marker in ("calibration file", "absolute time code", "class/unit selectors >", "unit >")
    )

    if is_ul_format:
        header_idx = None
        for idx, row in enumerate(preview):
            row_l = [_cell_str(c).lower() for c in row]
            if ("date" in row_l and "time" in row_l) or ("absolute time code" in row_l):
                header_idx = idx
                break

        if header_idx is not None:
            raw_headers = list(preview[header_idx])
            while raw_headers and _cell_str(raw_headers[-1]) == "":
                raw_headers.pop()

            skip_rows = set(range(header_idx + 1))
            unit_row = None

            for sub_idx in range(header_idx + 1, min(len(preview), header_idx + 5)):
                sub_l = " ".join(_cell_str(c).lower() for c in preview[sub_idx])
                if "unit >" in sub_l and "class/unit" not in sub_l:
                    unit_row = preview[sub_idx]
                    skip_rows.add(sub_idx)
                elif "class/unit selectors >" in sub_l:
                    skip_rows.add(sub_idx)

            col_names = []
            for i, h in enumerate(raw_headers):
                clean_h = re.sub(r"\s+", " ", _cell_str(h))
                if unit_row and i < len(unit_row):
                    u = _cell_str(unit_row[i])
                    if u and "unit >" not in u.lower():
                        clean_h = f"{clean_h} ({u})"
                col_names.append(clean_h)

            return "Identified: UL Data", _dedupe_columns(col_names), header_idx + 1, skip_rows

    # 2. Check for Rheem Dataq (2-row header: TESTTIME/ABSTIME + Test Time/Abs Time)
    if len(preview) >= 3:
        r0_upper = {_cell_str(c).upper() for c in preview[0]}
        r1_lower = {_cell_str(c).lower() for c in preview[1]}
        is_rheem_dataq = (
            ("TESTTIME" in r0_upper and "ABSTIME" in r0_upper)
            or ("test time" in r1_lower and "abs time" in r1_lower)
        )
        if is_rheem_dataq:
            r0 = list(preview[0])
            r1 = list(preview[1])
            while r0 and _cell_str(r0[-1]) == "" and (len(r1) < len(r0) or _cell_str(r1[len(r0) - 1]) == ""):
                r0.pop()
            max_len = max(len(r0), len(r1))
            # Trim trailing blanks beyond r0/r1
            while max_len > 0:
                t0 = _cell_str(r0[max_len - 1]) if max_len - 1 < len(r0) else ""
                t1 = _cell_str(r1[max_len - 1]) if max_len - 1 < len(r1) else ""
                if t0 == "" and t1 == "":
                    max_len -= 1
                else:
                    break

            col_names = []
            for i in range(max_len):
                tag = _cell_str(r0[i]) if i < len(r0) else ""
                desc = _cell_str(r1[i]) if i < len(r1) else ""
                if tag and desc and tag.lower() != desc.lower():
                    col_names.append(f"{tag} ({desc})")
                else:
                    col_names.append(tag or desc or f"Column_{i + 1}")

            return "Identified: Rheem Dataq", _dedupe_columns(col_names), 2, {0, 1}

    # 3. Standard single-row header
    raw_headers = list(preview[0])
    while raw_headers and _cell_str(raw_headers[-1]) == "":
        raw_headers.pop()
    col_names = _dedupe_columns([_cell_str(h) for h in raw_headers])
    return "General File", col_names, 1, {0}


def _coerce_numeric_object_cols(df: pd.DataFrame) -> pd.DataFrame:
    for c in df.columns:
        if df[c].dtype == "object":
            nonnull = df[c].dropna()
            if nonnull.empty:
                continue
            sample = nonnull.head(25).astype(str).str.strip()
            # Only coerce if sample values actually look numeric (avoid turning dates/strings into NaN)
            if sample.str.fullmatch(r"[-+]?\d*\.?\d+([eE][-+]?\d+)?").mean() >= 0.8:
                converted = pd.to_numeric(df[c], errors="coerce")
                if converted.notna().sum() >= len(nonnull) * 0.8:
                    df[c] = converted
    return df


def _read_formatted_dataframe(
    file_bytes: bytes,
    filename: str,
    sheet_name: str | None = None,
) -> tuple[pd.DataFrame, str, list[str], str | None]:
    fname_lower = filename.lower()

    # -----------------------------------------------------
    # Excel .xlsx / .xlsm (fast streaming openpyxl)
    # -----------------------------------------------------
    if fname_lower.endswith((".xlsx", ".xlsm")):
        wb = openpyxl.load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=True)
        try:
            sheet_names = list(wb.sheetnames)
            if not sheet_names:
                return pd.DataFrame(), "Empty Excel", [], None

            if sheet_name and sheet_name in sheet_names:
                active_sheet = sheet_name
            else:
                # Auto-pick the best sheet (prioritize Rheem/UL match, else widest/longest sheet)
                best_sheet = sheet_names[0]
                best_rank = -1
                for s_name in sheet_names:
                    ws_check = wb[s_name]
                    prev = [list(r) for r in itertools.islice(ws_check.iter_rows(values_only=True), 15)]
                    fmt, cols, _, _ = _detect_format_from_preview(prev)
                    rank = len(cols)
                    if fmt.startswith("Identified:"):
                        rank += 1000
                    if len(prev) >= 3:
                        rank += 50
                    if rank > best_rank:
                        best_rank = rank
                        best_sheet = s_name
                active_sheet = best_sheet

            ws = wb[active_sheet]
            row_iter = ws.iter_rows(values_only=True)
            preview = [list(r) for r in itertools.islice(row_iter, 15)]
            if not preview:
                return pd.DataFrame(), "Empty Excel Sheet", sheet_names, active_sheet

            detected_fmt, col_names, data_start_idx, skip_rows = _detect_format_from_preview(preview)
            n_cols = len(col_names)
            if n_cols == 0:
                return pd.DataFrame(), detected_fmt, sheet_names, active_sheet

            data_rows = []
            for r_idx in range(data_start_idx, len(preview)):
                if r_idx not in skip_rows:
                    row = preview[r_idx]
                    trimmed = [row[i] if i < len(row) else None for i in range(n_cols)]
                    if any(v is not None and str(v).strip() != "" for v in trimmed):
                        data_rows.append(trimmed)

            for row in row_iter:
                trimmed = [row[i] if i < len(row) else None for i in range(n_cols)]
                if any(v is not None and str(v).strip() != "" for v in trimmed):
                    data_rows.append(trimmed)

            df = pd.DataFrame(data_rows, columns=col_names)
            df = _coerce_numeric_object_cols(df)
            return df, detected_fmt, sheet_names, active_sheet
        finally:
            wb.close()

    # -----------------------------------------------------
    # Legacy Excel .xls
    # -----------------------------------------------------
    if fname_lower.endswith(".xls"):
        xl = pd.ExcelFile(io.BytesIO(file_bytes))
        sheet_names = list(xl.sheet_names)
        active_sheet = sheet_name if (sheet_name and sheet_name in sheet_names) else sheet_names[0]
        raw_df = xl.parse(active_sheet, header=None)
        preview = raw_df.head(15).values.tolist()
        detected_fmt, col_names, data_start_idx, skip_rows = _detect_format_from_preview(preview)
        n_cols = len(col_names)
        keep_indices = [i for i in range(data_start_idx, len(raw_df)) if i not in skip_rows]
        df = raw_df.iloc[keep_indices, :n_cols].copy()
        df.columns = col_names
        df = df.dropna(how="all").reset_index(drop=True)
        df = _coerce_numeric_object_cols(df)
        return df, detected_fmt, sheet_names, active_sheet

    # -----------------------------------------------------
    # CSV
    # -----------------------------------------------------
    text = _decode_csv_bytes(file_bytes)
    preview = list(itertools.islice(csv.reader(io.StringIO(text)), 15))
    if not preview:
        return pd.DataFrame(), "Empty CSV", [], None

    detected_fmt, col_names, _, skip_rows = _detect_format_from_preview(preview)
    if detected_fmt.startswith("Identified:"):
        df = pd.read_csv(
            io.StringIO(text),
            header=None,
            names=col_names,
            skiprows=sorted(skip_rows),
            usecols=range(len(col_names)),
        )
        return df, detected_fmt, [], None

    df = pd.read_csv(io.StringIO(text))
    df.columns = _dedupe_columns(df.columns.tolist())
    return df, "General CSV", [], None


def _safe_to_datetime(series: pd.Series) -> pd.Series:
    try:
        return pd.to_datetime(series, format="mixed", errors="coerce", cache=True)
    except (TypeError, ValueError):
        return pd.to_datetime(series, errors="coerce", cache=True)


def _name_score(col_name: str, keywords: tuple[str, ...]) -> int:
    clean = re.sub(r"[^a-z0-9]+", " ", str(col_name).strip().lower()).strip()
    tokens = set(clean.split())
    score = 0
    for kw in keywords:
        if kw == clean:
            score += 6
        elif kw in clean:
            score += 4
        elif kw in tokens:
            score += 3
    return score


def _clean_time_strings(s: pd.Series) -> pd.Series:
    s = s.astype(str).str.strip()
    s = s.str.replace(r"^(?:\d+\s+days\s+|1899-12-30\s+|1900-01-01\s+)", "", regex=True)
    return s


def _classify_column(df: pd.DataFrame, col: str) -> dict | None:
    sample = df[col].dropna().head(25)
    if sample.empty:
        return None

    clean_name = re.sub(r"[^a-z0-9]+", " ", str(col).strip().lower()).strip()
    dt_kw = ("datetime", "date time", "timestamp", "time stamp", "tstamp", "abs time", "abstime", "absolute time", "utc", "recorded at", "logged at")
    date_kw = ("date", "logdate", "sampledate", "ymd", "mdy", "dmy")
    time_kw = ("time", "clock", "hms", "abs", "elapsed", "epoch", "unix")

    has_any_time_name = (_name_score(col, dt_kw + date_kw + time_kw) > 0)

    if pd.api.types.is_datetime64_any_dtype(df[col]):
        valid_dt = sample.dropna()
        if not valid_dt.empty:
            is_midnight = (
                (valid_dt.dt.hour == 0).all()
                and (valid_dt.dt.minute == 0).all()
                and (valid_dt.dt.second == 0).all()
            )
            if is_midnight and _name_score(col, date_kw) > 0:
                return {"col": col, "kind": "date_str", "score": 70 + _name_score(col, date_kw)}
            if (valid_dt.dt.year <= 1900).all() and _name_score(col, time_kw) > 0:
                return {"col": col, "kind": "time_str", "score": 65 + _name_score(col, time_kw)}
        return {"col": col, "kind": "datetime", "score": 100 + _name_score(col, dt_kw)}

    if pd.api.types.is_numeric_dtype(df[col]):
        vals = pd.to_numeric(sample, errors="coerce").dropna()
        if vals.empty or not has_any_time_name:
            return None

        med = float(vals.median())
        all_int_like = bool((vals % 1 == 0).all())

        if all_int_like and (vals >= 19700101).all() and (vals <= 21001231).all() and _name_score(col, date_kw) > 0:
            return {"col": col, "kind": "date_yyyymmdd", "score": 70 + _name_score(col, date_kw)}

        if all_int_like and (vals >= 0).all() and (vals <= 235959).all() and _name_score(col, ("time", "hms", "clock")) > 0:
            if ((vals % 100) < 60).all() and (((vals // 100) % 100) < 60).all():
                return {"col": col, "kind": "time_hhmmss", "score": 60 + _name_score(col, time_kw)}

        if 1e18 <= med <= 2e19:
            return {"col": col, "kind": "epoch_ns", "score": 95 + _name_score(col, dt_kw)}
        if 1e15 <= med <= 2e16:
            return {"col": col, "kind": "epoch_us", "score": 95 + _name_score(col, dt_kw)}
        if 1e12 <= med <= 2e13:
            return {"col": col, "kind": "epoch_ms", "score": 95 + _name_score(col, dt_kw)}
        if 9e8 <= med <= 4e9:
            return {"col": col, "kind": "epoch_s", "score": 95 + _name_score(col, dt_kw)}
        if 25000 <= med <= 75000 and _name_score(col, ("date", "abs", "abstime", "timestamp", "time")) > 0:
            return {"col": col, "kind": "excel_days", "score": 95 + _name_score(col, dt_kw)}

        if (vals >= 0).all() and vals.is_monotonic_increasing:
            return {"col": col, "kind": "elapsed_s", "score": 45 + _name_score(col, ("abs time", "abstime", "elapsed", "time"))}

        return None

    s = _clean_time_strings(sample)
    s = s.str.replace(r"\s+00:00:00$", "", regex=True)
    s = s[s != ""]
    if s.empty:
        return None

    if s.str.fullmatch(r"[-+]?\d+(\.\d+)?").all():
        return None

    time_regex = r"^\d{1,2}:\d{2}(:\d{2}(\.\d+)?)?(\s?[APap][Mm])?$"
    if s.str.match(time_regex).mean() >= 0.8:
        return {"col": col, "kind": "time_str", "score": 65 + _name_score(col, time_kw)}

    has_delimiters = s.str.contains(r"[-/:T]|jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec", case=False, regex=True)
    if has_delimiters.mean() < 0.8:
        return None

    parsed = _safe_to_datetime(s)
    if parsed.notna().mean() < 0.8:
        return None

    valid_parsed = parsed.dropna()
    has_colon = s.str.contains(":").any()
    if not has_colon and (valid_parsed.dt.hour == 0).all() and (valid_parsed.dt.minute == 0).all() and (valid_parsed.dt.second == 0).all():
        return {"col": col, "kind": "date_str", "score": 70 + _name_score(col, date_kw)}

    bonus = _name_score(col, dt_kw) + (2 if "abs" in clean_name else 0)
    return {"col": col, "kind": "datetime_str", "score": 95 + bonus}


def analyze_time_candidates(df: pd.DataFrame) -> list[dict]:
    classified = []
    for col in df.columns:
        info = _classify_column(df, col)
        if info is not None:
            classified.append(info)

    candidates = []

    dates = [c for c in classified if c["kind"] in ("date_str", "date_yyyymmdd")]
    times = [c for c in classified if c["kind"] in ("time_str", "time_hhmmss")]
    for d in dates:
        for t in times:
            candidates.append({
                "label": f"Combined: '{d['col']}' + '{t['col']}'",
                "mode": "date_time_pair",
                "col1": d["col"],
                "col2": t["col"],
                "kind1": d["kind"],
                "kind2": t["kind"],
                "score": 115 + (d["score"] + t["score"]) // 10,
            })

    for c in classified:
        kind = c["kind"]
        if kind in ("datetime", "datetime_str"):
            label = f"DateTime column: '{c['col']}'"
        elif kind.startswith("epoch_"):
            unit = kind.split("_")[1]
            label = f"Epoch ({unit}) column: '{c['col']}'"
        elif kind == "excel_days":
            label = f"Excel DateTime column: '{c['col']}'"
        elif kind in ("time_str", "time_hhmmss"):
            label = f"Time-only column: '{c['col']}' (anchored to today)"
        elif kind in ("date_str", "date_yyyymmdd"):
            label = f"Date-only column: '{c['col']}'"
        elif kind == "elapsed_s":
            label = f"Elapsed/Abs seconds column: '{c['col']}' (converted to datetime)"
        else:
            continue

        candidates.append({
            "label": label,
            "mode": kind,
            "col1": c["col"],
            "col2": None,
            "kind1": kind,
            "kind2": None,
            "score": c["score"],
        })

    candidates.sort(key=lambda x: x["score"], reverse=True)
    return candidates


def build_datetime_series(df: pd.DataFrame, candidate: dict | None) -> pd.Series:
    if candidate is None:
        base = pd.Timestamp.today().normalize()
        return base + pd.to_timedelta(range(len(df)), unit="s")

    mode = candidate["mode"]
    c1, c2 = candidate["col1"], candidate["col2"]

    if mode == "date_time_pair":
        if pd.api.types.is_datetime64_any_dtype(df[c1]):
            d_str = df[c1].dt.strftime("%Y-%m-%d").fillna("")
        elif candidate["kind1"] == "date_yyyymmdd":
            d_str = pd.to_numeric(df[c1], errors="coerce").astype("Int64").astype(str)
            d_str = d_str.str.replace(r"^(\d{4})(\d{2})(\d{2})$", r"\1-\2-\3", regex=True)
        else:
            d_str = df[c1].astype(str).str.strip().str.replace(r"\s+00:00:00$", "", regex=True)

        if candidate["kind2"] == "time_hhmmss":
            t_str = pd.to_numeric(df[c2], errors="coerce").astype("Int64").astype(str).str.zfill(6)
            t_str = t_str.str.replace(r"^(\d{2})(\d{2})(\d{2})$", r"\1:\2:\3", regex=True)
        else:
            t_str = _clean_time_strings(df[c2])

        return _safe_to_datetime(d_str + " " + t_str)

    if mode in ("datetime", "datetime_str", "date_str"):
        return _safe_to_datetime(df[c1])

    if mode == "date_yyyymmdd":
        d_str = pd.to_numeric(df[c1], errors="coerce").astype("Int64").astype(str)
        return pd.to_datetime(d_str, format="%Y%m%d", errors="coerce")

    if mode in ("time_str", "time_hhmmss"):
        today_str = pd.Timestamp.today().strftime("%Y-%m-%d")
        if mode == "time_hhmmss":
            t_str = pd.to_numeric(df[c1], errors="coerce").astype("Int64").astype(str).str.zfill(6)
            t_str = t_str.str.replace(r"^(\d{2})(\d{2})(\d{2})$", r"\1:\2:\3", regex=True)
        else:
            t_str = _clean_time_strings(df[c1])

        dt = _safe_to_datetime(today_str + " " + t_str)
        rollovers = (dt.diff() < pd.Timedelta(hours=-12)).fillna(False).cumsum()
        return dt + rollovers * pd.Timedelta(days=1)

    if mode.startswith("epoch_"):
        unit = mode.split("_")[1]
        return pd.to_datetime(pd.to_numeric(df[c1], errors="coerce"), unit=unit, errors="coerce")

    if mode == "excel_days":
        return pd.to_datetime(pd.to_numeric(df[c1], errors="coerce"), unit="D", origin="1899-12-30", errors="coerce")

    if mode == "elapsed_s":
        base = pd.Timestamp.today().normalize()
        return base + pd.to_timedelta(pd.to_numeric(df[c1], errors="coerce"), unit="s")

    base = pd.Timestamp.today().normalize()
    return base + pd.to_timedelta(range(len(df)), unit="s")


@st.cache_data(show_spinner="Reading and analyzing file...")
def load_and_analyze_file(
    file_bytes: bytes,
    filename: str,
    sheet_name: str | None = None,
) -> tuple[pd.DataFrame, str, list[dict], list[str], str | None]:
    df, detected_fmt, sheet_names, active_sheet = _read_formatted_dataframe(file_bytes, filename, sheet_name)
    candidates = analyze_time_candidates(df)
    return df, detected_fmt, candidates, sheet_names, active_sheet


@st.cache_data(show_spinner="Parsing X-axis datetime...")
def get_cached_datetime(
    _df: pd.DataFrame,
    file_bytes: bytes,
    filename: str,
    sheet_name: str | None,
    candidate: dict | None,
) -> pd.Series:
    return build_datetime_series(_df, candidate)


# ---------------------------------------------------------
# 1. TWO IMPORT AREAS (ECONET DATA + TEST CELL DATA)
# ---------------------------------------------------------
up_col1, up_col2 = st.columns(2)

with up_col1:
    st.markdown("#### 1. Econet / General Data")
    econet_files = st.file_uploader(
        "Upload Econet or general file(s) (CSV / Excel)",
        type=["csv", "xlsx", "xls"],
        accept_multiple_files=True,
        key="econet_uploader",
    )

with up_col2:
    st.markdown("#### 2. Test Cell Data (Internal / External)")
    testcell_files = st.file_uploader(
        "Upload Test Cell file(s) (Rheem Dataq / UL Data — CSV / Excel)",
        type=["csv", "xlsx", "xls"],
        accept_multiple_files=True,
        key="testcell_uploader",
    )

combined_inputs = []
for idx, f in enumerate(econet_files or [], start=1):
    combined_inputs.append((f"E{idx}", "Econet", f))
for idx, f in enumerate(testcell_files or [], start=1):
    combined_inputs.append((f"T{idx}", "Test Cell", f))

if combined_inputs:
    datasets = {}
    all_variable_options = []
    any_large_file = False

    for fid, source_group, uploaded_file in combined_inputs:
        file_bytes = uploaded_file.getvalue()
        sheet_key = f"sheet_{fid}_{uploaded_file.name}"
        selected_sheet = st.session_state.get(sheet_key, None)

        df, detected_fmt, candidates, sheet_names, active_sheet = load_and_analyze_file(
            file_bytes, uploaded_file.name, selected_sheet
        )

        if len(df) > 50000:
            any_large_file = True

        badge = f"**{detected_fmt}**"
        summary_x = candidates[0]["label"] if candidates else "Synthetic 1s datetime"
        with st.expander(
            f"**{fid} — {uploaded_file.name}** | {badge} | {len(df):,} rows | X-Axis: {summary_x}",
            expanded=False,
        ):
            if len(sheet_names) > 1:
                st.selectbox(
                    f"Excel sheet for {fid}",
                    options=sheet_names,
                    index=sheet_names.index(active_sheet) if active_sheet in sheet_names else 0,
                    key=sheet_key,
                )

            if candidates:
                labels = [c["label"] for c in candidates]
                selected_label = st.selectbox(
                    f"Choose detected time source for {fid}",
                    options=labels,
                    index=0,
                    key=f"time_src_{fid}_{uploaded_file.name}_{active_sheet}",
                )
                chosen_candidate = candidates[labels.index(selected_label)]
            else:
                chosen_candidate = None
                st.warning("No Date/Time/Abs-Time column detected — using synthetic 1s datetime index.")

        x_datetime = get_cached_datetime(df, file_bytes, uploaded_file.name, active_sheet, chosen_candidate)
        numeric_cols = df.select_dtypes(include="number").columns.tolist()

        datasets[fid] = {
            "name": uploaded_file.name,
            "source_group": source_group,
            "detected_fmt": detected_fmt,
            "active_sheet": active_sheet,
            "df": df,
            "x_datetime": x_datetime,
            "numeric_cols": numeric_cols,
            "chosen_label": chosen_candidate["label"] if chosen_candidate else "none",
        }

        for col in numeric_cols:
            all_variable_options.append((fid, col))

    multi_file = len(datasets) > 1
    st.success(f"Ready! Loaded {len(datasets)} file(s) with {len(all_variable_options)} total numeric variables.")

    st.divider()

    # ---------------------------------------------------------
    # 2. DASHBOARD BUILDER (Rows, Columns, Speed, Sync, and Axes)
    # ---------------------------------------------------------
    st.markdown("### Dashboard Builder")

    col1, col2, col3, col4, col5 = st.columns(5)
    with col1:
        grid_rows = st.number_input("Number of Rows", min_value=1, max_value=10, value=1)
    with col2:
        grid_cols = st.number_input("Number of Columns", min_value=1, max_value=10, value=1)
    with col3:
        sync_zoom = st.checkbox("Sync zoom across graphs", value=True)
    with col4:
        show_markers = st.checkbox("Show point markers", value=False, help="Keep unchecked for fastest plotting")
    with col5:
        fast_downsample = st.checkbox(
            "Fast downsample (15k pts/file)",
            value=any_large_file,
            help="Speeds up huge files by plotting evenly spaced points per file",
        )

    plot_sources = {}
    for fid, data in datasets.items():
        df_i = data["df"]
        x_i = data["x_datetime"]
        if fast_downsample and len(df_i) > 15000:
            step = max(1, len(df_i) // 15000)
            plot_sources[fid] = (df_i.iloc[::step], x_i.iloc[::step])
        else:
            plot_sources[fid] = (df_i, x_i)

    total_graphs = grid_rows * grid_cols
    all_graphs_config = []

    st.markdown(f"**Configure your {total_graphs} graph(s) below:**")
    tabs = st.tabs([f"Graph {i + 1}" for i in range(total_graphs)])

    def format_var_option(opt: tuple[str, str]) -> str:
        fid, col_name = opt
        return f"[{fid}] {col_name}" if multi_file else col_name

    for i, tab in enumerate(tabs):
        with tab:
            st.subheader(f"Graph {i + 1} Setup")
            num_axes = st.number_input(
                f"How many Y-Axes for Graph {i + 1}?",
                min_value=1,
                max_value=10,
                value=1,
                key=f"axes_{i}",
            )

            graph_vars = []
            axis_cols = st.columns(num_axes)
            for a in range(num_axes):
                with axis_cols[a]:
                    selected = st.multiselect(
                        f"Axis {a + 1} Variables",
                        options=all_variable_options,
                        format_func=format_var_option,
                        key=f"g{i}_a{a}",
                    )
                    graph_vars.append(selected)

            all_graphs_config.append(graph_vars)

    st.divider()

    # ---------------------------------------------------------
    # 3. DRAW THE CUSTOM GRID & GRAPHS
    # ---------------------------------------------------------
    sync_note = "Zoom any graph to sync all — double-click to reset" if sync_zoom else "Independent zoom per graph"
    st.markdown(f"### Your Custom Dashboard *({sync_note})*")

    active_graphs = [
        [vars_list for vars_list in cfg if len(vars_list) > 0]
        for cfg in all_graphs_config
    ]
    has_any_data = any(len(g) > 0 for g in active_graphs)

    if not has_any_data:
        st.info("Select variables in the tabs above to generate your dashboard.")
    else:
        h_space = min(0.14, 0.5 / grid_cols) if grid_cols > 1 else 0.05
        v_space = min(0.10, 0.5 / grid_rows) if grid_rows > 1 else 0.08

        fig = make_subplots(
            rows=grid_rows,
            cols=grid_cols,
            shared_xaxes="all" if sync_zoom else False,
            subplot_titles=[f"Graph {i + 1}" for i in range(total_graphs)],
            horizontal_spacing=h_space,
            vertical_spacing=v_space,
        )

        trace_mode = "lines+markers" if show_markers else "lines"
        next_extra_y = total_graphs + 1
        first_active_idx = None

        for idx in range(1, total_graphs + 1):
            active_axes = active_graphs[idx - 1]
            if len(active_axes) == 0:
                continue

            if first_active_idx is None:
                first_active_idx = idx

            x_axis_name = "x" if idx == 1 else f"x{idx}"
            x_layout_key = "xaxis" if idx == 1 else f"xaxis{idx}"
            y_axis_name = "y" if idx == 1 else f"y{idx}"
            y_layout_key = "yaxis" if idx == 1 else f"yaxis{idx}"

            d0, d1 = fig.layout[x_layout_key].domain
            subplot_width = d1 - d0
            extra_axes = max(0, len(active_axes) - 2)
            shift = min(0.055, (subplot_width * 0.45) / extra_axes) if extra_axes > 0 else 0.0
            domain_end = d1 - (extra_axes * shift)
            fig.layout[x_layout_key].domain = [d0, domain_end]

            for axis_index, vars_in_axis in enumerate(active_axes):
                if axis_index == 0:
                    target_y = y_axis_name
                    fig.layout[y_layout_key].update(title="Axis 1", side="left")
                else:
                    target_y = f"y{next_extra_y}"
                    target_y_layout = f"yaxis{next_extra_y}"
                    next_extra_y += 1

                    if axis_index == 1:
                        fig.layout[target_y_layout] = dict(
                            title="Axis 2",
                            side="right",
                            overlaying=y_axis_name,
                            anchor=x_axis_name,
                        )
                    else:
                        pos = min(1.0, domain_end + shift * (axis_index - 1))
                        fig.layout[target_y_layout] = dict(
                            title=f"Axis {axis_index + 1}",
                            side="right",
                            overlaying=y_axis_name,
                            anchor="free",
                            position=pos,
                        )

                for fid, var in vars_in_axis:
                    src_df, src_x = plot_sources[fid]
                    label_prefix = f"[{fid}] " if multi_file else ""
                    trace_name = (
                        f"G{idx} {label_prefix}{var}"
                        if total_graphs > 1
                        else f"{label_prefix}{var}"
                    )

                    fig.add_trace(
                        go.Scattergl(
                            x=src_x,
                            y=src_df[var],
                            name=trace_name,
                            mode=trace_mode,
                            connectgaps=False,
                            xaxis=x_axis_name,
                            yaxis=target_y,
                        )
                    )

        anchor_x = "x" if first_active_idx == 1 else f"x{first_active_idx}"
        for k in range(1, total_graphs + 1):
            xk = "xaxis" if k == 1 else f"xaxis{k}"
            if sync_zoom and k != first_active_idx:
                fig.layout[xk].matches = anchor_x
            fig.layout[xk].showticklabels = True
            fig.layout[xk].type = "date"

        ui_key = "|".join(f"{d['name']}:{d['active_sheet']}:{d['chosen_label']}" for d in datasets.values()) + f"|{sync_zoom}"
        fig.update_layout(
            height=max(480, 380 * grid_rows),
            hovermode="x unified",
            uirevision=ui_key,
            margin=dict(t=80, b=40),
            legend=dict(orientation="h", yanchor="bottom", y=1.03, xanchor="left", x=0),
        )

        st.plotly_chart(fig)
