# ============================================================
# PART 0 – Setup, Imports & Export Configuration
# ============================================================
# Purpose:
# - Import all required libraries
# - Configure project-relative input and export paths
# - Support Power BI CSV exports
# - Support optional email notifications

import pandas as pd
import numpy as np
from datetime import date, datetime
import os
import re  # for parsing frequency text like "6 months"

# For email alerts
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText

# -------- OneDrive export folder (CHANGE THIS) --------
# Example: C:\Users\sohan\OneDrive\PM_Export_For_PowerBI
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent

EXPORT_FOLDER = BASE_DIR / "exports"
EXPORT_FOLDER.mkdir(parents=True, exist_ok=True)

print("Export folder:", EXPORT_FOLDER)
# ============================================================
# PART 1 – Load & Inspect Dataset (Header Fix + Column Mapping)
# ============================================================
# Purpose:
# - Load the Excel file even though it has extra header rows
# - Detect the REAL header row (the one with SL.no, EQPT no., Machine, Plant, Cell)
# - Build a clean DataFrame with proper column names
# - Map logical roles: machine_id, plant, VSM/cell, frequency, plan_date
# - Identify month columns (Jan, Feb, ... Dec) that contain maintenance history

# Configure the authorized input Excel file
input_path = Path(
    os.getenv("PM_INPUT_FILE", "input/maintenance_data.xlsx")
)

file_path = (
    input_path if input_path.is_absolute()
    else BASE_DIR / input_path
)

if not file_path.is_file():
    raise FileNotFoundError(
        f"Input Excel file not found: {file_path}\n"
        "Please configure the PM_INPUT_FILE environment variable."
    )

df_raw0 = pd.read_excel(file_path, header=None)

# 2) Detect the header row using keywords we know exist
header_row = None
for i, row in df_raw0.iterrows():
    row_str = " ".join(
        str(x).lower()
        for x in row.values
        if not (pd.isna(x) or str(x).strip() == "")
    )
    if ("eqpt" in row_str or "eqp" in row_str) and "machine" in row_str and "plant" in row_str:
        header_row = i
        break

if header_row is None:
    raise ValueError(
        "Could not identify the Excel header row. "
        "Please verify the input workbook structure."
    )

print(f"Detected header row index: {header_row}")

header_values = df_raw0.iloc[header_row].astype(str).tolist()
df_raw = df_raw0.iloc[header_row + 1:].copy()
df_raw.columns = header_values

df_raw = df_raw.dropna(how="all", axis=0)
df_raw = df_raw.dropna(how="all", axis=1)
df_raw.reset_index(drop=True, inplace=True)

print("Dataset shape:", df_raw.shape)
print("\nColumns:")
print(list(df_raw.columns))
print("\nFirst 10 rows:")
print(df_raw.head(10))


def guess_column_safe(df, keywords, default=None):
    """
    Find a column matching the given keywords.
    Return None if no matching column is found.
    """
    cols = list(df.columns)

    for col in cols:
        col_l = str(col).lower().strip()

        if any(k in col_l for k in keywords):
            return col

    if default is not None and default in cols:
        return default

    return None


# ---------- Map logical roles to actual columns ----------
machine_id_col = guess_column_safe(df_raw, ["eqpt", "equipment", "machine", "asset", "instrument"])
plant_col      = guess_column_safe(df_raw, ["plant", "location", "site"])
vsm_col        = guess_column_safe(df_raw, ["cell", "vsm", "area", "shop", "line", "value stream"])
frequency_col  = guess_column_safe(df_raw, ["freq", "frequency"])
plan_date_col  = guess_column_safe(df_raw, ["effective", "date", "plan", "schedule"])
actual_date_col = None  # not present in this sheet

if machine_id_col is None:
    raise ValueError("Machine ID column not found.")


print("\n--- Column Mapping (auto-guessed, please verify) ---")
print("machine_id_col:", machine_id_col)
print("plant_col      :", plant_col)
print("vsm_col        :", vsm_col)
print("frequency_col  :", frequency_col)
print("plan_date_col  :", plan_date_col)
print("actual_date_col:", actual_date_col)

# Month history columns (Jan–Dec)
month_keywords = ["jan", "feb", "mar", "apr", "may", "jun",
                  "jul", "aug", "sep", "oct", "nov", "dec"]

month_cols = [
    col for col in df_raw.columns
    if any(m in str(col).lower() for m in month_keywords)
]

if not month_cols:
    raise ValueError(
        "No monthly maintenance columns found. "
        "Please verify the Excel column headers."
    )

print("\nMonth history columns detected:")
print(month_cols)
# ============================================================
# PART 2 – Data Cleaning & Outlier Handling
# ============================================================
# Purpose:
# - Use monthly columns (Jan–Dec) as historical maintenance records
# - Adapt to mixed date types (Excel datetime + text like "7-Feb", "3rd aug")
# - Unpivot into one maintenance_date column
# - Compute service_interval_days and remove short-interval outliers
# - Build equipment master (all machines) for later prediction & summaries

id_cols = [machine_id_col]
if plant_col and plant_col in df_raw.columns:
    id_cols.append(plant_col)
if vsm_col and vsm_col in df_raw.columns:
    id_cols.append(vsm_col)
if frequency_col and frequency_col in df_raw.columns:
    id_cols.append(frequency_col)

df_month = df_raw[id_cols + month_cols].copy()

df_long = df_month.melt(
    id_vars=id_cols,
    value_vars=month_cols,
    var_name="month_col",
    value_name="maintenance_raw"
)

df_long = df_long[~df_long["maintenance_raw"].isna()].copy()
df_long = df_long[df_long["maintenance_raw"].astype(str).str.strip() != ""].copy()
df_long.reset_index(drop=True, inplace=True)


def clean_date_string(s: str) -> str:
    s = str(s).lower().strip()
    s = re.sub(r"(\d+)(st|nd|rd|th)", r"\1", s)
    s = re.sub(r"[^0-9a-z/:\- ]", " ", s)
    s = re.sub(r"\s+", " ", s)
    return s.strip()

def parse_any_date(val):
    if isinstance(val, (pd.Timestamp, datetime, date)):
        return pd.to_datetime(val)
    if isinstance(val, (int, float)) and not pd.isna(val):
        try:
            return pd.to_datetime(val, origin="1899-12-30", unit="D")
        except Exception:
            pass
    s = clean_date_string(val)
    if s == "":
        return pd.NaT
    return pd.to_datetime(s, dayfirst=True, errors="coerce")

df_long["maintenance_date"] = df_long["maintenance_raw"].apply(parse_any_date)
df_long = df_long[~df_long["maintenance_date"].isna()].copy()

if df_long.empty:

    print(
        "\n[WARNING] No valid monthly maintenance dates found."
    )

    if plan_date_col is None:
        raise ValueError(
            "No valid monthly dates found and "
            "no plan date column is available."
        )

    fallback_cols = [
        c for c in [
            machine_id_col,
            plant_col,
            vsm_col,
            frequency_col,
            plan_date_col
        ]
        if c is not None and c in df_raw.columns
    ]

    df_fallback = df_raw[fallback_cols].copy()

    df_fallback["maintenance_date"] = pd.to_datetime(
        df_fallback[plan_date_col],
        errors="coerce"
    )

    df_fallback = df_fallback.dropna(
        subset=["maintenance_date"]
    )

    df_long = df_fallback

    if df_long.empty:
        raise ValueError(
            "No valid maintenance dates available for processing."
        )

df_long = df_long.sort_values(by=[machine_id_col, "maintenance_date"])

df_long["prev_maintenance_date"] = df_long.groupby(machine_id_col)["maintenance_date"].shift(1)
df_long["service_interval_days"] = (
    df_long["maintenance_date"] - df_long["prev_maintenance_date"]
).dt.days

df_long["machine_avg_interval"] = df_long.groupby(machine_id_col)["service_interval_days"].transform("mean")

outlier_mask = (
    df_long["service_interval_days"].notna() &
    (
        (df_long["service_interval_days"] < 10) |
        (df_long["service_interval_days"] < 0.5 * df_long["machine_avg_interval"])
    )
)

print("\nOutlier intervals removed:", outlier_mask.sum())

df_clean = df_long.loc[~outlier_mask].copy()

print("Cleaned dataset shape (event-level):", df_clean.shape)
print("\nSample after cleaning:")
print(df_clean.head())


# ---------- Equipment master (all machines) ----------
master_cols = [machine_id_col]
for col in [plant_col, vsm_col, frequency_col]:
    if col and col in df_raw.columns and col not in master_cols:
        master_cols.append(col)

df_master = df_raw[master_cols].drop_duplicates(subset=[machine_id_col]).reset_index(drop=True)
if df_master.empty:
    raise ValueError(
        "Equipment master is empty. "
        "Check the machine ID data."
    )

print("\nEquipment master (unique machines):", df_master.shape)
print(df_master.head())
# ============================================================
# PART 3 – Feature Engineering
# ============================================================
# Purpose:
# - Add year/month features for time-based KPIs

df_feat = df_clean.copy()

df_feat["maintenance_year"] = df_feat["maintenance_date"].dt.year
df_feat["maintenance_month"] = df_feat["maintenance_date"].dt.month

df_feat["plan_year"] = df_feat["maintenance_date"].dt.year
df_feat["plan_month"] = df_feat["maintenance_date"].dt.month

df_feat["planned_pm_flag"] = True
df_feat["actual_pm_done_flag"] = True

print("\nFeature-engineered columns added:")
print([c for c in df_feat.columns if c not in df_raw.columns])
print("\nSample df_feat:")
print(df_feat.head())
# ============================================================
# PART 4 – Rule-based Interval from History + Frequency (NO ML)
# ============================================================
# Purpose:
# - Use actual service_interval_days to compute per-machine average interval
# - If some machines have no valid history, fall back to textual frequency
# - Ensure every machine has 'fallback_interval_days' for prediction.

df_interval = df_feat.copy()
df_interval["avg_interval_days"] = df_interval.groupby(machine_id_col)["service_interval_days"].transform("mean")

def frequency_to_days(value):
    s = str(value).lower().strip()
    if "-" in s and ":" in s:
        return np.nan
    if "month" in s or "mon" in s:
        m = re.search(r"(\d+)", s)
        if m:
            return float(m.group(1)) * 30.0
    return np.nan

df_interval["fallback_interval_days"] = df_interval["avg_interval_days"]

if frequency_col and frequency_col in df_interval.columns:
    freq_days = df_interval[frequency_col].apply(frequency_to_days)
    df_interval["fallback_interval_days"] = np.where(
        df_interval["fallback_interval_days"].isna(),
        freq_days,
        df_interval["fallback_interval_days"]
    )

df_interval["fallback_interval_days"] = df_interval["fallback_interval_days"].fillna(90.0)

print("\nSample of fallback_interval_days (history + frequency):")
display_cols = [
    machine_id_col,
    "service_interval_days",
    "avg_interval_days",
    "fallback_interval_days"
]

if frequency_col is not None:
    display_cols.insert(3, frequency_col)

print(df_interval[display_cols].head())

# ============================================================
# PART 5 – Predict Next Maintenance Dates & Status (ALL Machines)
# ============================================================
# Purpose:
# - Use BOTH event history (df_interval) and machine master (df_master)
# - Every machine gets a predicted next due date & status
# - Dates are standardized to 'YYYY-MM-DD'

from datetime import date

def predict_next_maintenance_rule_based_all(
    df_interval,
    df_master,
    machine_id_col,
    plant_col=None,
    vsm_col=None
):
    machine_stats = (
        df_interval
        .groupby(machine_id_col)
        .agg(
            last_maintenance_date=("maintenance_date", "max"),
            avg_interval_days=("service_interval_days", "mean"),
            hist_fallback_interval=("fallback_interval_days", "mean")
        )
        .reset_index()
    )

    master = df_master.copy()

    if frequency_col and frequency_col in master.columns:
        master["freq_interval_days"] = master[frequency_col].apply(frequency_to_days)
    else:
        master["freq_interval_days"] = np.nan

    merged = master.merge(machine_stats, on=machine_id_col, how="left")

    merged["final_interval_days"] = merged["hist_fallback_interval"]
    merged["final_interval_days"] = merged["final_interval_days"].combine_first(merged["freq_interval_days"])
    merged["final_interval_days"] = merged["final_interval_days"].fillna(90.0)

    today_ts = pd.Timestamp(date.today())
    merged["last_maintenance_date"] = merged["last_maintenance_date"].fillna(
        today_ts - pd.to_timedelta(merged["final_interval_days"], unit="D")
    )

    merged["predicted_next_due_date"] = (
        merged["last_maintenance_date"] +
        pd.to_timedelta(merged["final_interval_days"].round().astype(int), unit="D")
    )

    merged["days_remaining"] = (
        merged["predicted_next_due_date"] - today_ts
    ).dt.days

    def classify_status(dr):
        if pd.isna(dr):
            return "Unknown"
        if dr < 0:
            return "Overdue"
        elif dr == 0:
            return "Due Today"
        elif 1 <= dr <= 3:
            return "Due Soon"
        else:
            return "Upcoming"

    merged["status"] = merged["days_remaining"].apply(classify_status)

    cols_to_show = [machine_id_col]
    if plant_col and plant_col in merged.columns:
        cols_to_show.append(plant_col)
    if vsm_col and vsm_col in merged.columns:
        cols_to_show.append(vsm_col)

    cols_to_show += [
        "last_maintenance_date",
        "predicted_next_due_date",
        "final_interval_days",
        "days_remaining",
        "status",
    ]

    result = merged[cols_to_show].copy()
    result.rename(columns={"final_interval_days": "predicted_next_interval_days"}, inplace=True)

    for col in ["last_maintenance_date", "predicted_next_due_date"]:
        result[col] = pd.to_datetime(result[col]).dt.strftime("%Y-%m-%d")

    return result


pred_results = predict_next_maintenance_rule_based_all(
    df_interval=df_interval,
    df_master=df_master,
    machine_id_col=machine_id_col,
    plant_col=plant_col,
    vsm_col=vsm_col,
)

print("\nPredicted next maintenance dates (ALL machines) – sample:")
print(pred_results.head())
print("\nTotal machines in master:", df_master[machine_id_col].nunique())
print("Total machines in predictions:", pred_results[machine_id_col].nunique())
# ============================================================
# PART 6 – KPI & Dashboard Data
# ============================================================
# Purpose:
# - Plan vs Actual (history treated as completed PMs)
# - Monthly & Yearly PM %
# - Plant/VSM summary using ALL machines

def compute_pm_plan_vs_actual_simple(df_interval, plant_col=None, vsm_col=None):
    temp = df_interval.copy()
    temp["plan_month"] = temp["maintenance_date"].dt.to_period("M")

    group_keys = ["plan_month"]
    if plant_col and plant_col in temp.columns:
        group_keys.append(plant_col)
    if vsm_col and vsm_col in temp.columns:
        group_keys.append(vsm_col)

    planned = (
        temp.groupby(group_keys)
        .size()
        .reset_index(name="planned_count")
    )

    planned["actual_count"] = planned["planned_count"]
    planned["gap"] = 0
    planned["pm_percent"] = 100.0

    return planned

pm_plan_actual = compute_pm_plan_vs_actual_simple(
    df_interval, plant_col=plant_col, vsm_col=vsm_col
)

print("\nPM Plan vs Actual (history-based) – sample:")
print(pm_plan_actual.head())


def compute_pm_percentages(pm_plan_actual_df):
    df_kpi = pm_plan_actual_df.copy()
    df_kpi["year"] = df_kpi["plan_month"].dt.year
    df_kpi["month"] = df_kpi["plan_month"].dt.month

    monthly = df_kpi.copy()

    group_keys = ["year"]
    if plant_col and plant_col in df_kpi.columns:
        group_keys.append(plant_col)
    if vsm_col and vsm_col in df_kpi.columns:
        group_keys.append(vsm_col)

    yearly = (
        df_kpi.groupby(group_keys)
        .agg(planned_total=("planned_count", "sum"),
             actual_total=("actual_count", "sum"))
        .reset_index()
    )
    yearly["pm_percent_yearly"] = np.where(
        yearly["planned_total"] > 0,
        yearly["actual_total"] / yearly["planned_total"] * 100,
        np.nan
    )

    return monthly, yearly

pm_monthly, pm_yearly = compute_pm_percentages(pm_plan_actual)

print("\nPM % Monthly (sample):")
print(pm_monthly.head())
print("\nPM % Yearly (sample):")
print(pm_yearly.head())


def compute_plant_vsm_summary(df_master, df_interval, pred_results,
                              plant_col=None, vsm_col=None):
    current_year = date.today().year

    events = df_interval.copy()
    events_year = events[events["maintenance_year"] == current_year]

    group_keys = []
    if plant_col and plant_col in df_master.columns:
        group_keys.append(plant_col)
    if vsm_col and vsm_col in df_master.columns:
        group_keys.append(vsm_col)

    if not group_keys:
        print("\n[INFO] No plant/cell column – skipping plant/VSM summary.")
        return None

    total_machines = (
        df_master.groupby(group_keys)[machine_id_col]
        .nunique()
        .reset_index(name="total_machines")
    )

    pm_completed_ytd = (
        events_year.groupby(group_keys)
        .size()
        .reset_index(name="pm_completed_ytd")
    )

    summary = pd.merge(total_machines, pm_completed_ytd,
                       on=group_keys, how="left")
    summary["pm_completed_ytd"] = summary["pm_completed_ytd"].fillna(0)

    if pred_results is not None:
        overdue = pred_results[pred_results["status"] == "Overdue"].copy()
        overdue_group = group_keys.copy()
        overdue_counts = (
            overdue.groupby(overdue_group)
            .size()
            .reset_index(name="overdue_count")
        )
        summary = pd.merge(summary, overdue_counts,
                           on=group_keys, how="left")
        summary["overdue_count"] = summary["overdue_count"].fillna(0)
    else:
        summary["overdue_count"] = 0

    summary["theoretical_planned_ytd"] = summary["pm_completed_ytd"] + summary["overdue_count"]
    summary["pm_percent_ytd"] = np.where(
        summary["theoretical_planned_ytd"] > 0,
        summary["pm_completed_ytd"] / summary["theoretical_planned_ytd"] * 100,
        np.nan
    )

    return summary

plant_vsm_summary = compute_plant_vsm_summary(
    df_master,
    df_interval,
    pred_results,
    plant_col=plant_col,
    vsm_col=vsm_col
)

print("\nPlant / Cell Summary (sample):")
print(plant_vsm_summary.head() if plant_vsm_summary is not None else "No summary.")
# ============================================================
# PART 6A – Export Tables For Power BI (OneDrive)
# ============================================================

def export_to_powerbi(df, filename):

    if df is None or df.empty:
        print(f"[WARNING] No data available for {filename}")
        return

    file = EXPORT_FOLDER / filename

    df.to_csv(file, index=False)

    print(f"[EXPORT] {filename} saved at {file}")

export_to_powerbi(pred_results, "pred_results.csv")
export_to_powerbi(pm_plan_actual, "pm_plan_actual.csv")
export_to_powerbi(pm_monthly, "pm_monthly.csv")
export_to_powerbi(pm_yearly, "pm_yearly.csv")

if plant_vsm_summary is not None:
    export_to_powerbi(plant_vsm_summary, "plant_vsm_summary.csv")
# ============================================================
# PART 7 – Email Notification Function (Admin Alerts)
# ============================================================

def build_email_summary_tables(pred_results):
    overdue_df = pred_results[pred_results["status"] == "Overdue"].copy()
    due_today_df = pred_results[pred_results["status"] == "Due Today"].copy()
    due_soon_df = pred_results[pred_results["status"] == "Due Soon"].copy()
    return overdue_df, due_today_df, due_soon_df


def df_to_html_table(df, title):
    if df.empty:
        return f"<h3>{title}</h3><p>No records.</p>"
    return f"<h3>{title}</h3>" + df.to_html(index=False, border=1)


def send_pm_alert_email(pred_results,
                        admin_email="admin@example.com",
                        smtp_server="smtp.office365.com",
                        smtp_port=587,
                        smtp_username="your_username",
                        smtp_password="your_password",
                        from_email="pm-calibration-system@yourcompany.com",
                        extra_recipients=None):
    overdue_df, due_today_df, due_soon_df = build_email_summary_tables(pred_results)

    if not admin_email:
        raise ValueError("Admin email address is required.")

    if extra_recipients is None:
        extra_recipients = []

    recipients = [admin_email] + extra_recipients

    html_body = "<html><body>"
    html_body += "<h2>Auto PM Calibration – Daily Alert</h2>"
    html_body += "<p>This is an automated notification from the Auto PM Calibration Trigger System.</p>"
    html_body += df_to_html_table(overdue_df, "Overdue PMs")
    html_body += df_to_html_table(due_today_df, "PMs Due Today")
    html_body += df_to_html_table(due_soon_df, "PMs Due in Next 3 Days (Due Soon)")
    html_body += "<p>Regards,<br>Auto PM Calibration System</p>"
    html_body += "</body></html>"

    msg = MIMEMultipart("alternative")
    msg["Subject"] = "Daily PM Calibration Alerts"
    msg["From"] = from_email
    msg["To"] = ", ".join(recipients)

    msg.attach(MIMEText(html_body, "html"))

    try:
        with smtplib.SMTP(
    smtp_server,
    smtp_port,
    timeout=30
) as server:
            server.starttls()
            server.login(smtp_username, smtp_password)
            server.sendmail(from_email, recipients, msg.as_string())
        print("Alert email sent to:", recipients)
    except Exception as e:
        print("Error sending email (check SMTP settings):", e)
# ============================================================
# PART 8 – Optional Email Notification Execution
# ============================================================


if __name__ == "__main__":

    admin_email = os.getenv("PM_ADMIN_EMAIL")
    smtp_username = os.getenv("PM_SMTP_USER")
    smtp_password = os.getenv("PM_SMTP_PASS")

    if all([admin_email, smtp_username, smtp_password]):

        send_pm_alert_email(
            pred_results,
            admin_email=admin_email,
            smtp_server=os.getenv(
                "PM_SMTP_SERVER", "smtp.gmail.com"
            ),
            smtp_port=int(
                os.getenv("PM_SMTP_PORT", "587")
            ),
            smtp_username=smtp_username,
            smtp_password=smtp_password,
            from_email=smtp_username
        )

    else:
        print("[INFO] Email alerts skipped. Configure email settings.")

    print("\n[INFO] Auto PM Calibration script completed.")
    print("[INFO] CSV files exported to:", EXPORT_FOLDER)