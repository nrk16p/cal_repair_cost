from flask import Flask, request, render_template, send_file
import pandas as pd
import numpy as np
import os
from io import BytesIO

app = Flask(__name__)

# ============================================================
# INDEX
# ============================================================
@app.route("/")
def index():
    return render_template("index.html")


# ============================================================
# UPLOAD
# ============================================================
@app.route("/upload", methods=["POST"])
def upload_file():
    if "ldt_file" not in request.files or "gpm_file" not in request.files or "cost_file" not in request.files:
        return "Missing file", 400

    ldt_file = request.files["ldt_file"]
    gpm_file = request.files["gpm_file"]
    cost_file = request.files["cost_file"]

    if not ldt_file.filename or not gpm_file.filename or not cost_file.filename:
        return "No selected file", 400

    try:
        tdm, trailer, cost_with_fleet, recheck_df = process_files(ldt_file, gpm_file, cost_file)
    except Exception as e:
        # Return readable error (Render logs will show traceback if you raise)
        return f"Processing error: {e}", 400

    output = BytesIO()
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        tdm.to_excel(writer, sheet_name="tdm", index=False)
        trailer.to_excel(writer, sheet_name="Trailer", index=False)
        cost_with_fleet.to_excel(writer, sheet_name="cost_with_fleet", index=False)
        recheck_df.to_excel(writer, sheet_name="recheck_total", index=False)

    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name="allocation_result.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


# ============================================================
# BALANCED ALLOCATION
# ============================================================
def allocate_with_balance(df, cost_col, ratio_col="สัดส่วน"):
    """
    Allocate trailer cost to rows by ratio. If ratio=0, allocate full cost to that row.
    Then balance the rounding/float diff so group sum == original group cost exactly.
    Group key = 'หาง'
    """
    df = df.copy()

    df["_allocated"] = np.where(
        df[ratio_col] == 0,
        df[cost_col],
        df[ratio_col] * df[cost_col],
    )

    group_sum = df.groupby("หาง")["_allocated"].transform("sum")
    diff = df[cost_col] - group_sum

    first_mask = df.groupby("หาง").cumcount() == 0
    df.loc[first_mask, "_allocated"] += diff[first_mask]

    return df["_allocated"]


# ============================================================
# CORE LOGIC
# ============================================================
def process_files(ldt_file, gpm_file, cost_file):
    # ----------------------------
    # LOAD LDT
    # ----------------------------
    ldt = pd.read_excel(ldt_file, skiprows=1)
    ldt = ldt[["หัว", "หาง", "ค่าจัดส่ง"]].copy()

    ldt["หัว"] = ldt["หัว"].astype(str).str.strip()
    ldt["หาง"] = ldt["หาง"].astype(str).str.strip()
    ldt["ค่าจัดส่ง"] = pd.to_numeric(ldt["ค่าจัดส่ง"], errors="coerce").fillna(0.0)

    grouped = ldt.groupby(["หัว", "หาง"], as_index=False)["ค่าจัดส่ง"].sum()
    trailer_sum = ldt.groupby("หาง", as_index=False)["ค่าจัดส่ง"].sum()

    df_ratio = grouped.merge(
        trailer_sum,
        on="หาง",
        how="left",
        suffixes=("_pair", "_total"),
    )

    df_ratio["ค่าจัดส่ง_total"] = df_ratio["ค่าจัดส่ง_total"].fillna(0.0)

    df_ratio["สัดส่วน"] = np.divide(
        df_ratio["ค่าจัดส่ง_pair"],
        df_ratio["ค่าจัดส่ง_total"],
        out=np.zeros(len(df_ratio)),
        where=df_ratio["ค่าจัดส่ง_total"] != 0,
    )

    sum_ratio = df_ratio.groupby("หาง")["สัดส่วน"].transform("sum")
    df_ratio["สัดส่วน"] = np.where(sum_ratio != 0, df_ratio["สัดส่วน"] / sum_ratio, 0.0)

    df_ratio["หัว-หาง"] = df_ratio["หัว"] + "-" + df_ratio["หาง"]

    # ----------------------------
    # LOAD COST
    # ----------------------------
    cost = pd.read_excel(cost_file, sheet_name="all")
    cost["ทะเบียน"] = cost["ทะเบียน"].astype(str).str.strip()

    cost_cols = ["ทะเบียน", "ค่าอะไหล่", "ยาง", "PM", "อุบัติเหตุ"]
    missing = [c for c in cost_cols if c not in cost.columns]
    if missing:
        raise ValueError(f"COST sheet 'all' missing columns: {missing}")

    cost = cost[cost_cols].copy()
    for c in ["ค่าอะไหล่", "ยาง", "PM", "อุบัติเหตุ"]:
        cost[c] = pd.to_numeric(cost[c], errors="coerce").fillna(0.0)

    # =========================================================
    # PROCESS GPM
    # =========================================================
    def process_sheet(sheet_name):
        df = pd.read_excel(gpm_file, sheet_name=sheet_name, skiprows=2)
        df = df[["หัว", "หาง"]].copy()

        df["หัว"] = df["หัว"].ffill()
        df["หัว"] = df["หัว"].astype(str).str.strip()
        df["หาง"] = df["หาง"].astype(str).str.strip()
        df["หัว-หาง"] = df["หัว"] + "-" + df["หาง"]

        # ratio from LDT head-tail by trailer
        df = df.merge(df_ratio[["หัว-หาง", "สัดส่วน"]], on="หัว-หาง", how="left")
        df["สัดส่วน"] = df["สัดส่วน"].fillna(0.0)

        # ----- Trailer cost -----
        df = df.merge(cost, left_on="หาง", right_on="ทะเบียน", how="left")
        for c in ["ค่าอะไหล่", "ยาง", "PM", "อุบัติเหตุ"]:
            df[c] = df[c].fillna(0.0)

        df["ค่าอะไหล่-หาง"] = allocate_with_balance(df, "ค่าอะไหล่")
        df["ยาง-หาง"] = allocate_with_balance(df, "ยาง")
        df["อุบัติเหตุ-หาง"] = allocate_with_balance(df, "อุบัติเหตุ")

        # (PM trailer allocation is NOT done in your original logic; keep same behavior)
        df["PM-หาง"] = 0.0

        # ----- Head cost -----
        df = df.merge(
            cost,
            left_on="หัว",
            right_on="ทะเบียน",
            how="left",
            suffixes=("", "_หัว"),
        )
        for c in ["ค่าอะไหล่_หัว", "ยาง_หัว", "PM_หัว", "อุบัติเหตุ_หัว"]:
            if c not in df.columns:
                df[c] = 0.0
            df[c] = df[c].fillna(0.0)

        count_head = df["หัว"].value_counts()
        df["count_head"] = df["หัว"].map(count_head).fillna(1).astype(int)

        for col in ["ค่าอะไหล่", "ยาง", "PM", "อุบัติเหตุ"]:
            df[f"{col}-หัว"] = df[f"{col}_หัว"] / df["count_head"]

        # cleanup helper columns (optional)
        return df

    # NOTE: Your workbook must contain these exact sheet names
    tdm = process_sheet("tdm")
    trailer = process_sheet("Trailer")

    # =========================================================
    # COST WITH FLEET
    # =========================================================
    tdm_head = set(tdm["หัว"].astype(str))
    tdm_tail = set(tdm["หาง"].astype(str))
    trailer_head = set(trailer["หัว"].astype(str))
    trailer_tail = set(trailer["หาง"].astype(str))

    fleets, positions = [], []

    for reg in cost["ทะเบียน"].astype(str):
        f, p = [], []

        if reg in tdm_head:
            f.append("TDM")
            p.append("หัว")
        if reg in tdm_tail:
            f.append("TDM")
            p.append("หาง")
        if reg in trailer_head:
            f.append("Trailer")
            p.append("หัว")
        if reg in trailer_tail:
            f.append("Trailer")
            p.append("หาง")

        if not f:
            fleets.append("NotFound")
            positions.append("None")
        else:
            fleets.append(",".join(sorted(set(f))))
            positions.append(",".join(sorted(set(p))))

    cost_with_fleet = cost.copy()
    cost_with_fleet["Fleet"] = fleets
    cost_with_fleet["Position"] = positions

    # =========================================================
    # RECHECK TOTAL (Split by Fleet)
    # =========================================================
    combined_map = {"TDM": tdm, "Trailer": trailer}
    summary_rows = []

    for fleet_name in ["TDM", "Trailer"]:
        cost_fleet = cost_with_fleet[cost_with_fleet["Fleet"].str.contains(fleet_name, na=False)]
        alloc_df = combined_map[fleet_name]

        for metric in ["ค่าอะไหล่", "PM", "ยาง", "อุบัติเหตุ"]:
            cost_total = float(cost_fleet[metric].sum())

            if metric == "PM":
                allocated_total = float(alloc_df["PM-หัว"].sum())
            else:
                allocated_total = float(alloc_df[f"{metric}-หัว"].sum() + alloc_df[f"{metric}-หาง"].sum())

            summary_rows.append(
                {
                    "Fleet": fleet_name,
                    "Metric": metric,
                    "Cost Total": cost_total,
                    "Allocated Total": allocated_total,
                    "Diff": allocated_total - cost_total,
                }
            )

    recheck_df = pd.DataFrame(summary_rows)
    return tdm, trailer, cost_with_fleet, recheck_df


# Render/Gunicorn will call "app" directly.
# For local dev you can uncomment below.
# if __name__ == "__main__":
#     app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 7777)))