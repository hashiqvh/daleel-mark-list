import argparse
import os
import re
from typing import Optional, Tuple, List

import pandas as pd


def looks_like_english(text: str) -> bool:
    if not isinstance(text, str):
        return False
    # Contains at least one ASCII letter
    has_latin = re.search(r"[A-Za-z]", text) is not None
    if not has_latin:
        return False
    # Avoid if it contains Arabic range heavily (basic filter)
    has_arabic = re.search(r"[\u0600-\u06FF]", text) is not None
    return has_latin and not has_arabic


def score_series_as_english(series: pd.Series) -> float:
    if series is None or series.empty:
        return 0.0
    non_null = series.dropna()
    if non_null.empty:
        return 0.0
    values = non_null.astype(str).head(1000)  # sample to limit cost
    if values.empty:
        return 0.0
    matches = values.apply(looks_like_english)
    return float(matches.mean())


def pick_english_name_column(df: pd.DataFrame) -> Optional[str]:
    if df is None or df.empty:
        return None

    # Normalize headers: lower-case, trim, collapse internal spaces
    def norm_header(h: str) -> str:
        h = str(h).strip().lower()
        h = re.sub(r"\s+", " ", h)
        return h

    normalized_cols = {col: norm_header(col) for col in df.columns}

    # 1) Strong header keyword heuristics
    preferred_keywords = [
        ("name", "english"),
        ("student", "english"),
        ("student name", "english"),
        ("full name", "english"),
        ("name in english", None),
        ("english name", None),
    ]

    # 0) Exact header match priority (e.g., "Student Name In English")
    exact_targets = {
        "student name in english",
        "student name (in english)",
        "name in english",
        "english name",
    }
    for col, norm in normalized_cols.items():
        if norm in exact_targets:
            return col

    for col, norm in normalized_cols.items():
        for k1, k2 in preferred_keywords:
            if k2 is None:
                if k1 in norm:
                    return col
            else:
                if k1 in norm and k2 in norm:
                    return col

    # 2) If there is any column that has "name" and not Arabic hint, prefer it
    name_like = [
        col for col, norm in normalized_cols.items() if "name" in norm
    ]
    if name_like:
        # Rank by english-looking content
        best_col = None
        best_score = -1.0
        for col in name_like:
            score = score_series_as_english(df[col])
            if score > best_score:
                best_score = score
                best_col = col
        if best_score > 0:  # at least some english content
            return best_col

    # 3) Fallback: score all columns, choose best if it looks reasonable
    best_col = None
    best_score = 0.0
    for col in df.columns:
        score = score_series_as_english(df[col])
        if score > best_score:
            best_score = score
            best_col = col
    if best_score >= 0.3:  # threshold so we don't pick a bad column
        return best_col

    return None


def pick_column_by_exact_label(df: pd.DataFrame, target_label: str) -> Optional[str]:
    if df is None or df.empty:
        return None
    def norm_header(h: str) -> str:
        h = str(h).strip().lower()
        h = re.sub(r"\s+", " ", h)
        return h
    normalized_cols = {col: norm_header(col) for col in df.columns}
    target_norm = norm_header(target_label)
    for col, norm in normalized_cols.items():
        if norm == target_norm:
            return col
    return None


def read_all_sheets_as_candidates(path: str) -> Tuple[pd.DataFrame, str]:
    # Read all sheets, try to pick best from the first sheet that yields a good column
    xl = pd.ExcelFile(path)
    for sheet_name in xl.sheet_names:
        df = xl.parse(sheet_name=sheet_name, dtype=str)
        if not df.empty:
            return df, sheet_name
    # If all empty, return empty from first sheet
    return pd.DataFrame(), xl.sheet_names[0] if xl.sheet_names else "Sheet1"


def normalize_key(value: str) -> str:
    if value is None:
        return ""
    s = str(value)
    # Remove spaces and non-alphanumerics, upper-case, strip leading zeros
    s = re.sub(r"[^0-9A-Za-z]", "", s).upper()
    s = s.lstrip("0")
    return s


def build_merged_dataframe(
    input_path: str,
    merge_marks_path: Optional[str] = None,
    mapping_path: Optional[str] = None,
) -> pd.DataFrame:
    if not os.path.exists(input_path):
        raise FileNotFoundError(f"Input file not found: {input_path}")

    df, _ = read_all_sheets_as_candidates(input_path)
    if df.empty:
        raise ValueError("The input Excel file appears to be empty.")

    name_col = pick_english_name_column(df)
    if not name_col:
        raise ValueError(
            "Could not automatically detect the English name column. Please ensure the header includes keywords like 'Name (English)'."
        )
    daleel_col = pick_column_by_exact_label(df, "Daleel number2")
    output_cols: List[str] = [c for c in [daleel_col, name_col] if c]
    result = df[output_cols].copy()

    # Mapping merge
    if mapping_path:
        mapping_df, _ = read_all_sheets_as_candidates(mapping_path)
        if mapping_df.empty:
            raise ValueError("The mapping Excel file appears to be empty.")

        def norm_header(h: str) -> str:
            h = str(h).strip().lower()
            h = re.sub(r"\s+", " ", h)
            return h

        def is_daleel_col(name: str) -> bool:
            n = norm_header(name)
            if n in {"daleel number2", "daleel number 2", "daleel no 2", "daleel no2"}:
                return True
            return ("daleel" in n) and ("number2" in n or "number 2" in n or "no 2" in n or "no2" in n)

        def is_student_code_col(name: str) -> bool:
            n = norm_header(name)
            return n in {"student code", "studentcode", "student id", "studentid", "student number", "student no", "studentno", "code"}

        def is_division_code_col(name: str) -> bool:
            n = norm_header(name)
            return n in {"division code", "divisioncode", "division", "division id", "section code", "class code"}

        map_daleel = None
        map_student_code = None
        for c in mapping_df.columns:
            if is_daleel_col(c):
                map_daleel = c
            elif is_student_code_col(c):
                map_student_code = c
        if not map_daleel and not map_student_code:
            available = ", ".join([str(c) for c in mapping_df.columns])
            raise ValueError(
                "Mapping file must have either 'Daleel number2' or 'Student code' column. "
                f"Found columns: {available}"
            )
        if not daleel_col:
            raise ValueError("'Daleel number2' is required in the main file to merge mapping.")

        left_key = result[daleel_col].map(normalize_key)
        right_series = mapping_df[map_daleel] if map_daleel else mapping_df[map_student_code]
        right_key = right_series.map(normalize_key)

        result = result.copy()
        result["__join_key__map"] = left_key
        mapping_df = mapping_df.copy()
        mapping_df["__join_key__map"] = right_key
        right_cols = [c for c in mapping_df.columns if c not in {"__join_key__map"}]
        result = pd.merge(
            result,
            mapping_df[["__join_key__map", *right_cols]],
            on="__join_key__map",
            how="left",
        ).drop(columns=["__join_key__map"])

    # Marks merge
    if merge_marks_path:
        marks_df, _ = read_all_sheets_as_candidates(merge_marks_path)
        if marks_df.empty:
            raise ValueError("The marks Excel file appears to be empty.")

        def norm_header2(h: str) -> str:
            h = str(h).strip().lower()
            h = re.sub(r"\s+", " ", h)
            return h

        min_no_col = None
        for c in marks_df.columns:
            if norm_header2(c) in {"min. no.", "min no", "min. no", "min no.", "min number", "min. number"}:
                min_no_col = c
                break
        if not min_no_col:
            for c in marks_df.columns:
                if "min" in norm_header2(c) and "no" in norm_header2(c):
                    min_no_col = c
                    break
        if not min_no_col:
            raise ValueError("Could not find 'Min. No.' column in the marks file.")
        if not daleel_col:
            raise ValueError("'Daleel number2' is required to merge but was not found in the first file.")

        left_key = result[daleel_col].map(normalize_key)
        right_key = marks_df[min_no_col].map(normalize_key)

        result = result.copy()
        result["__join_key__"] = left_key
        marks_df = marks_df.copy()
        marks_df["__join_key__"] = right_key

        desired_subjects = ["Rel","ARABIC","ISMS","ENG","SL","SCIENCE","SST","MATH","MSCS","IT","ART","PE","WE"]
        norm_to_actual = {norm_header2(c): c for c in marks_df.columns}
        selected_subject_cols: List[str] = []
        for sub in desired_subjects:
            key = norm_header2(sub)
            if key in norm_to_actual:
                selected_subject_cols.append(norm_to_actual[key])
        # Include columns after 'Sec'
        sec_idx = None
        for idx, c in enumerate(list(marks_df.columns)):
            if norm_header2(c) == "sec":
                sec_idx = idx
                break
        if sec_idx is not None and sec_idx + 1 < len(marks_df.columns):
            after_sec_cols = list(marks_df.columns)[sec_idx + 1 :]
            for c in after_sec_cols:
                if c in {"__join_key__", min_no_col}:
                    continue
                if c not in selected_subject_cols:
                    selected_subject_cols.append(c)

        if not selected_subject_cols:
            selected_subject_cols = [c for c in marks_df.columns if c not in {"__join_key__", min_no_col}]

        result = pd.merge(
            result,
            marks_df[["__join_key__", *selected_subject_cols]],
            on="__join_key__",
            how="left",
        ).drop(columns=["__join_key__"])

        # Order columns
        final_order: List[str] = []
        if daleel_col and daleel_col in result.columns:
            final_order.append(daleel_col)
        if name_col in result.columns:
            final_order.append(name_col)
        for sub in ["Rel","ARABIC","ISMS","ENG","SL","SCIENCE","SST","MATH","MSCS","IT","ART","PE","WE"]:
            if sub in result.columns:
                final_order.append(sub)
            else:
                for c in result.columns:
                    if c.strip().upper() == sub:
                        final_order.append(c)
                        break
        remaining = [c for c in result.columns if c not in final_order]
        result = result[final_order + remaining]

    subset_cols: List[str] = [c for c in [daleel_col, name_col] if c]
    if subset_cols:
        result = result.dropna(how="all", subset=subset_cols)
    return result


import zipfile


def extract_english_names(
    input_path: str,
    output_path: Optional[str] = None,
    merge_marks_path: Optional[str] = None,
    mapping_path: Optional[str] = None,
    sl_filter: Optional[str] = None,
    filter_column: Optional[str] = None,
    second_filter_column: Optional[str] = None,
    second_filter_value: Optional[str] = None,
) -> str:
    if not os.path.exists(input_path):
        raise FileNotFoundError(f"Input file not found: {input_path}")

    df, sheet_name = read_all_sheets_as_candidates(input_path)
    if df.empty:
        raise ValueError("The input Excel file appears to be empty.")

    col = pick_english_name_column(df)
    if not col:
        raise ValueError(
            "Could not automatically detect the English name column. "
            "Please ensure the header includes keywords like 'Name (English)'."
        )

    # Optionally include "Daleel number2" if present
    daleel_col = pick_column_by_exact_label(df, "Daleel number2")
    output_cols: List[str] = [c for c in [daleel_col, col] if c]

    names = df[output_cols].copy()

    # If a mapping file is provided, merge by Daleel number2 (left) == Daleel number2 (right)
    if mapping_path:
        mapping_df, _ = read_all_sheets_as_candidates(mapping_path)
        if mapping_df.empty:
            raise ValueError("The mapping Excel file appears to be empty.")

        def norm_header(h: str) -> str:
            h = str(h).strip().lower()
            h = re.sub(r"\s+", " ", h)
            return h

        # Helper to match flexible header variants
        def is_daleel_col(name: str) -> bool:
            n = norm_header(name)
            if n in {"daleel number2", "daleel number 2", "daleel no 2", "daleel no2"}:
                return True
            return ("daleel" in n) and ("number2" in n or "number 2" in n or "no 2" in n or "no2" in n)

        def is_student_code_col(name: str) -> bool:
            n = norm_header(name)
            return n in {
                "student code",
                "studentcode",
                "student id",
                "studentid",
                "student number",
                "student no",
                "studentno",
                "code",
            }

        def is_division_code_col(name: str) -> bool:
            n = norm_header(name)
            return n in {
                "division code",
                "divisioncode",
                "division",
                "division id",
                "section code",
                "class code",
            }

        # Required columns in mapping: Daleel number2 OR Student code (to match main Daleel number2); optional: Division code
        map_daleel = None
        map_student_code = None
        map_division_code = None
        for c in mapping_df.columns:
            if is_daleel_col(c):
                map_daleel = c
            elif is_student_code_col(c):
                map_student_code = c
            elif is_division_code_col(c):
                map_division_code = c
        if not map_daleel and not map_student_code:
            available = ", ".join([str(c) for c in mapping_df.columns])
            raise ValueError(
                "Mapping file must have either 'Daleel number2' or 'Student code' column. "
                f"Found columns: {available}"
            )

        if not daleel_col:
            raise ValueError("'Daleel number2' is required in the main file to merge mapping.")

        left_key = names[daleel_col].map(normalize_key)
        # Prefer mapping on its Daleel column; else map its Student Code to main Daleel number2
        right_series = mapping_df[map_daleel] if map_daleel else mapping_df[map_student_code]
        right_key = right_series.map(normalize_key)

        names = names.copy()
        names["__join_key__map"] = left_key
        mapping_df = mapping_df.copy()
        mapping_df["__join_key__map"] = right_key

        right_cols = [c for c in mapping_df.columns if c not in {"__join_key__map"}]
        merged_map = pd.merge(
            names,
            mapping_df[["__join_key__map", *right_cols]],
            on="__join_key__map",
            how="left",
        ).drop(columns=["__join_key__map"])
        names = merged_map

    # If a marks file is provided, merge by Daleel number2 (left) == Min. No. (right)
    if merge_marks_path:
        marks_df, _ = read_all_sheets_as_candidates(merge_marks_path)
        if marks_df.empty:
            raise ValueError("The marks Excel file appears to be empty.")

        # Find Min. No. column (normalize header: case/space-insensitive)
        def norm_header(h: str) -> str:
            h = str(h).strip().lower()
            h = re.sub(r"\s+", " ", h)
            return h

        min_no_col = None
        for c in marks_df.columns:
            if norm_header(c) in {"min. no.", "min no", "min. no", "min no.", "min number", "min. number"}:
                min_no_col = c
                break
        if not min_no_col:
            # fallback: try exact token presence
            for c in marks_df.columns:
                if "min" in norm_header(c) and "no" in norm_header(c):
                    min_no_col = c
                    break
        if not min_no_col:
            raise ValueError("Could not find 'Min. No.' column in the marks file.")

        # Prepare join keys
        if not daleel_col:
            raise ValueError("'Daleel number2' is required to merge but was not found in the first file.")

        left_key = names[daleel_col].map(normalize_key)
        right_key = marks_df[min_no_col].map(normalize_key)

        names = names.copy()
        names["__join_key__"] = left_key
        marks_df = marks_df.copy()
        marks_df["__join_key__"] = right_key

        # Avoid duplicate id column in output
        # Select only specific subject columns if present, in the requested order
        desired_subjects = ["Rel","ARABIC","ISMS","ENG","SL","SCIENCE","SST","MATH","MSCS","IT","ART","PE","WE",
        ]
        def norm_header(h: str) -> str:
            h = str(h).strip().lower()
            h = re.sub(r"\s+", " ", h)
            return h
        norm_to_actual = {norm_header(c): c for c in marks_df.columns}
        selected_subject_cols: List[str] = []
        for sub in desired_subjects:
            key = norm_header(sub)
            if key in norm_to_actual:
                selected_subject_cols.append(norm_to_actual[key])
        # Additionally, include all columns that come AFTER the 'Sec' header in the marks file
        # Detect 'Sec' case-insensitively and append all subsequent columns in order
        sec_idx = None
        for idx, c in enumerate(list(marks_df.columns)):
            if norm_header(c) == "sec":
                sec_idx = idx
                break
        if sec_idx is not None and sec_idx + 1 < len(marks_df.columns):
            after_sec_cols = list(marks_df.columns)[sec_idx + 1 :]
            # Exclude join helper and id column; keep order and remove duplicates
            for c in after_sec_cols:
                if c in {"__join_key__", min_no_col}:
                    continue
                if c not in selected_subject_cols:
                    selected_subject_cols.append(c)
        # Fallback to include any other columns except join key and id if none matched
        if not selected_subject_cols:
            selected_subject_cols = [c for c in marks_df.columns if c not in {"__join_key__", min_no_col}]

        merged = pd.merge(
            names,
            marks_df[["__join_key__", *selected_subject_cols]],
            on="__join_key__",
            how="left",
        ).drop(columns=["__join_key__"])
        # Reorder columns to requested final order if possible
        final_order: List[str] = []
        # Daleel number2 first if present
        if daleel_col and daleel_col in merged.columns:
            final_order.append(daleel_col)
        # Student Name In English
        if col in merged.columns:
            final_order.append(col)
        # Division Code (from mapping), try best-known labels
        possible_division_labels = [
            "Division code","Division Code","division code","division","Division","division id","Section code","Class code",
        ]
        division_actual = None
        for label in possible_division_labels:
            if label in merged.columns:
                division_actual = label
                break
        if division_actual:
            final_order.append(division_actual)
        # Append subjects in requested order where present
        for sub in ["Rel","Sec","ARABIC","ISMS","ENG","SL","SCIENCE","SST","MATH","MSCS","IT","ART","PE","WE"]:
            if sub in merged.columns:
                final_order.append(sub)
            else:
                # try case-insensitive match
                for c in merged.columns:
                    if c.strip().upper() == sub:
                        final_order.append(c)
                        break
        # Add any remaining columns not already included
        remaining = [c for c in merged.columns if c not in final_order]
        names = merged[final_order + remaining]
    # Keep rows unless both key fields are empty; don't drop due to missing marks
    subset_cols: List[str] = [c for c in [daleel_col, col] if c]
    if subset_cols:
        names = names.dropna(how="all", subset=subset_cols)

    if output_path is None:
        base = os.path.splitext(os.path.basename(input_path))[0]
        suffix = "_english_names"
        if merge_marks_path:
            suffix += "_marks"
        if mapping_path:
            suffix += "_map"
        output_path = os.path.join(os.path.dirname(input_path), f"{base}{suffix}.xlsx")

    # If SL filter requested, or SL column exists with NM/M values, handle accordingly
    def find_col_case_insensitive(df: pd.DataFrame, target: str) -> Optional[str]:
        t = target.strip().lower()
        for c in df.columns:
            if str(c).strip().lower() == t:
                return c
        return None

    # Apply up to two filters before output when explicitly requested
    def apply_value_filter(df: pd.DataFrame, column_name: str, value: str) -> pd.DataFrame:
        col = find_col_case_insensitive(df, column_name)
        if col is None:
            return pd.DataFrame()
        series_upper = df[col].astype(str).str.strip().str.upper()
        wanted = str(value).strip().upper()
        return df[series_upper == wanted]

    filter_col_name = filter_column or "Rel"
    sl_col = find_col_case_insensitive(names, filter_col_name)
    if sl_col is not None and sl_filter is not None:
        # Write only the requested filter(s) as a single Excel
        filtered = apply_value_filter(names, filter_col_name, sl_filter)
        if second_filter_column and second_filter_value is not None and not filtered.empty:
            filtered = apply_value_filter(filtered, second_filter_column, second_filter_value)
        # If no matching rows, signal no file by returning empty string
        if filtered.empty:
            return ""
        if output_path is None:
            base = os.path.splitext(os.path.basename(input_path))[0]
            suffix = "_english_names"
            if merge_marks_path:
                suffix += "_marks"
            if mapping_path:
                suffix += "_map"
            wanted_primary = str(sl_filter).strip().upper()
            if second_filter_column and second_filter_value is not None:
                wanted_secondary = str(second_filter_value).strip().upper()
                output_path = os.path.join(
                    os.path.dirname(input_path),
                    f"{base}{suffix}_{second_filter_column}_{wanted_secondary}_{filter_col_name}_{wanted_primary}.xlsx",
                )
            else:
                output_path = os.path.join(
                    os.path.dirname(input_path), f"{base}{suffix}_{wanted_primary}.xlsx"
                )
        filtered.to_excel(output_path, index=False)
        return output_path

    if sl_col is not None:
        series_upper = names[sl_col].astype(str).str.strip().str.upper()
        has_nm = (series_upper == "NM").any()
        has_m = (series_upper == "M").any()
        if has_nm or has_m:
            base_no_ext, _ = os.path.splitext(output_path)
            nm_path = f"{base_no_ext}_NM.xlsx"
            m_path = f"{base_no_ext}_M.xlsx"
            if has_nm:
                nm_df = names[series_upper == "NM"]
                if not nm_df.empty:
                    nm_df.to_excel(nm_path, index=False)
                else:
                    nm_path = ""
            if has_m:
                m_df = names[series_upper == "M"]
                if not m_df.empty:
                    m_df.to_excel(m_path, index=False)
                else:
                    m_path = ""
            zip_path = f"{base_no_ext}_by_SL.zip"
            with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
                if has_nm and nm_path:
                    zf.write(nm_path, arcname=os.path.basename(nm_path))
                if has_m and m_path:
                    zf.write(m_path, arcname=os.path.basename(m_path))
            # Only return zip if it contains at least one file
            if len(zipfile.ZipFile(zip_path).namelist()) > 0:
                return zip_path
            # Otherwise, fall through to default single output

    # Default: single Excel output
    names.to_excel(output_path, index=False)
    return output_path


def main():
    parser = argparse.ArgumentParser(
        description="Extract the student name in English column to a new .xlsx file."
    )
    parser.add_argument(
        "input",
        help="Path to the source .xlsx file (e.g., exported students list).",
    )
    parser.add_argument(
        "-o",
        "--output",
        help="Optional path for the output .xlsx file.",
        default=None,
    )
    parser.add_argument(
        "-m",
        "--marks",
        help="Optional path to a second .xlsx containing marks to merge on Min. No.",
        default=None,
    )
    parser.add_argument(
        "-p",
        "--map",
        help="Optional path to a third .xlsx mapping Daleel number2 to Student code and Division code.",
        default=None,
    )
    args = parser.parse_args()

    output_path = extract_english_names(args.input, args.output, args.marks, args.map)
    print(f"Saved English names to: {output_path}")


if __name__ == "__main__":
    main()


