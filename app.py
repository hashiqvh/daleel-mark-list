import os
import tempfile
from uuid import uuid4
from flask import Flask, render_template, request, send_file, abort, redirect, url_for

from main import extract_english_names, build_merged_dataframe

# Simple in-memory token store mapping token -> generated file paths
TOKEN_STORE = {}


def create_app() -> Flask:
    app = Flask(
        __name__,
        template_folder=os.path.join(os.path.dirname(__file__), "templates"),
        static_folder=os.path.join(os.path.dirname(__file__), "static"),
    )

    @app.get("/")
    def index():
        return render_template("index.html")

    @app.post("/extract")
    def extract():
        upload = request.files.get("file")
        marks_upload = request.files.get("file2")
        map_upload = request.files.get("file3")
        if not upload or upload.filename == "":
            abort(400, "No first file uploaded")

        # Only allow xlsx
        if not upload.filename.lower().endswith(".xlsx"):
            abort(400, "Please upload an .xlsx file for the first file")
        if marks_upload and marks_upload.filename and not marks_upload.filename.lower().endswith(".xlsx"):
            abort(400, "Please upload an .xlsx file for the second file")
        if map_upload and map_upload.filename and not map_upload.filename.lower().endswith(".xlsx"):
            abort(400, "Please upload an .xlsx file for the mapping file")

        # Use a persistent temp dir per request token so we can serve multiple files
        token = uuid4().hex
        base_dir = os.path.join(tempfile.gettempdir(), "daleel_uploads", token)
        os.makedirs(base_dir, exist_ok=True)

        input_path = os.path.join(base_dir, upload.filename)
        upload.save(input_path)

        marks_path = None
        if marks_upload and marks_upload.filename:
            marks_path = os.path.join(base_dir, marks_upload.filename)
            marks_upload.save(marks_path)
        map_path = None
        if map_upload and map_upload.filename:
            map_path = os.path.join(base_dir, map_upload.filename)
            map_upload.save(map_path)

        # Build once to avoid repeated heavy work
        merged_df = build_merged_dataframe(input_path, merge_marks_path=marks_path, mapping_path=map_path)

        # Helper to write filtered DataFrame
        def write_filtered(df, out_name):
            path = os.path.join(base_dir, out_name)
            if df is not None and not df.empty:
                df.to_excel(path, index=False)
                return path
            return ""

        # Generate NM and M (Rel)
        rel_col = None
        for c in merged_df.columns:
            if str(c).strip().lower() == "rel":
                rel_col = c
                break
        nm_path = ""
        m_path = ""
        if rel_col:
            upper = merged_df[rel_col].astype(str).str.strip().str.upper()
            nm_path = write_filtered(merged_df[upper == "NM"], "output_Rel_NM.xlsx")
            m_path = write_filtered(merged_df[upper == "M"], "output_Rel_M.xlsx")

        # Generate SL-language specific files dynamically based on values in marks file
        dynamic_sl_paths = {}
        dynamic_subject_col_paths = {}
        subject_columns = []
        if marks_path and os.path.exists(marks_path):
            try:
                import pandas as pd  # local import to avoid import at module load time  # pyright: ignore[reportMissingImports]
                xl = pd.ExcelFile(marks_path)
                marks_df = None
                for sheet in xl.sheet_names:
                    df_tmp = xl.parse(sheet_name=sheet, dtype=str)
                    if not df_tmp.empty:
                        marks_df = df_tmp
                        break
                if marks_df is not None and not marks_df.empty:
                    # find 'SL' column case-insensitive
                    sl_col = None
                    for c in marks_df.columns:
                        if str(c).strip().lower() == "sl":
                            sl_col = c
                            break
                    if sl_col:
                        values = (
                            marks_df[sl_col]
                            .dropna()
                            .astype(str)
                            .map(lambda s: s.strip())
                            .replace("", None)
                            .dropna()
                        )
                        unique_vals = sorted({v for v in values if v.strip().upper() not in {"NM", "M"}}, key=lambda x: x.upper())[:25]
                        for v in unique_vals:
                            safe = "".join(ch if ch.isalnum() or ch in ("-", "_") else "_" for ch in v)
                            out_path = os.path.join(base_dir, f"output_SL_{safe}.xlsx")
                            # Filter on merged_df by SL = v
                            sl_col = None
                            for c in merged_df.columns:
                                if str(c).strip().lower() == "sl":
                                    sl_col = c
                                    break
                            p = ""
                            if sl_col:
                                mask = merged_df[sl_col].astype(str).str.strip().str.casefold() == str(v).strip().casefold()
                                p = write_filtered(merged_df[mask], f"output_SL_{safe}.xlsx")
                            if p and os.path.exists(p):
                                dynamic_sl_paths[v] = p

                    # Build dynamic subject files: per column after 'Sec'
                    # Find 'Sec' index case-insensitive
                    sec_idx = None
                    for idx, c in enumerate(list(marks_df.columns)):
                        if str(c).strip().lower() == "sec":
                            sec_idx = idx
                            break
                    if sec_idx is not None and sec_idx + 1 < len(marks_df.columns):
                        after_sec_cols = list(marks_df.columns)[sec_idx + 1 :]
                        # Identify core columns from merged_df
                        def find_col_ci(df, target):
                            t = str(target).strip().lower()
                            for c in df.columns:
                                if str(c).strip().lower() == t:
                                    return c
                            return None
                        daleel_ci = find_col_ci(merged_df, "Daleel number2")
                        name_ci = find_col_ci(merged_df, "Student Name In English")
                        if name_ci is None:
                            for c in merged_df.columns:
                                if "name" in str(c).strip().lower():
                                    name_ci = c
                                    break
                        division_ci = None
                        for cand in ["Division code","Division Code","division code","division","division id","section code","class code"]:
                            division_ci = find_col_ci(merged_df, cand)
                            if division_ci:
                                break
                        core_cols = [c for c in [daleel_ci, name_ci, division_ci] if c]
                        for subj_col in after_sec_cols:
                            subj_ci = None
                            for c in merged_df.columns:
                                if str(c).strip().lower() == str(subj_col).strip().lower():
                                    subj_ci = c
                                    break
                            if subj_ci is None:
                                continue
                            safe_subj = "".join(ch if str(ch).isalnum() or ch in ("-", "_") else "_" for ch in str(subj_col))
                            p = write_filtered(merged_df[[*core_cols, subj_ci]], f"output_SUBCOL_{safe_subj}.xlsx")
                            if p and os.path.exists(p):
                                dynamic_subject_col_paths[str(subj_col)] = p
                                subject_columns.append(str(subj_col))
            except Exception:
                # If anything goes wrong, skip dynamic SL generation silently
                dynamic_sl_paths = {}

        files = {}
        if nm_path and os.path.exists(nm_path):
            files["NM"] = nm_path
        if m_path and os.path.exists(m_path):
            files["M"] = m_path
        # Add dynamic SL files
        for label, p in dynamic_sl_paths.items():
            files[f"SL_{label}"] = p
        # Add dynamic Subject files (column-based)
        for subj, p in dynamic_subject_col_paths.items():
            files[f"SUBCOL_{subj}"] = p

        if not files:
            # Fallback: write single merged file
            single_path = write_filtered(merged_df, "output.xlsx")
            return send_file(
                single_path,
                as_attachment=True,
                download_name=os.path.basename(single_path),
                mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

        # Persist both files and the dynamic label list for rendering
        TOKEN_STORE[token] = {
            "files": files,
            "sl_labels": list(dynamic_sl_paths.keys()),
            "subject_columns": subject_columns,
        }
        return redirect(url_for("result", token=token))

    @app.get("/result/<token>")
    def result(token: str):
        entry = TOKEN_STORE.get(token)
        if not entry:
            abort(404)
        files = entry["files"]
        sl_labels = entry.get("sl_labels", [])
        subject_columns = entry.get("subject_columns", [])
        return render_template(
            "result.html",
            token=token,
            has_nm=("NM" in files),
            has_m=("M" in files),
            sl_labels=sl_labels,
            subject_columns=subject_columns,
        )

    @app.get("/download/<token>/<which>")
    def download(token: str, which: str):
        entry = TOKEN_STORE.get(token)
        if not entry:
            abort(404)
        files = entry["files"]
        key_raw = which.strip()
        # Allow keys like NM, M, SL_Malayalam, SL_Urdu
        key = key_raw if key_raw in files else key_raw.upper()
        if key not in files:
            abort(404)
        path = files[key]
        return send_file(
            path,
            as_attachment=True,
            download_name=os.path.basename(path),
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    return app


if __name__ == "__main__":
    app = create_app()
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)), debug=True)


