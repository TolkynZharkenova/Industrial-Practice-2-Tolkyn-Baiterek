import pandas as pd

# Function to check if a date is a holiday or weekend
def is_holiday(date_str, holidays):
    """Check if date (DD.MM.YYYY) is a holiday or Saturday/Sunday."""
    if date_str in holidays:
        return True
    try:
        d = pd.to_datetime(date_str, format="%d.%m.%Y", errors="coerce")
        if d is not pd.NaT and d.weekday() >= 5:  # 5=Saturday, 6=Sunday
            return True
    except:
        pass
    return False

# Function to get interval name based on minutes
def get_interval_name(minutes):
    if minutes <= 0:
        return "без опоздания"
    elif minutes < 5:
        return "до 5 минут"
    elif minutes < 10:
        return "до 10 минут"
    elif minutes < 15:
        return "до 15 минут"
    elif minutes < 20:
        return "до 20 минут"
    elif minutes < 25:
        return "до 25 минут"
    elif minutes < 30:
        return "до 30 минут"
    elif minutes < 35:
        return "до 35 минут"
    elif minutes < 40:
        return "до 40 минут"
    elif minutes < 45:
        return "до 45 минут"
    elif minutes < 50:
        return "до 50 минут"
    elif minutes < 55:
        return "до 55 минут"
    elif minutes < 60:
        return "до 60 минут"
    else:
        return "более 60 минут"

# Function to determine end of day status
def end_of_day_status(td):
    if td < pd.Timedelta(0):
        return "Ранний уход"
    return "Вовремя"

# Function to get work start time based on employee schedule
def get_work_start_time(pin, schedule_mapping):
    """Get work start time based on employee ID and schedule mapping."""
    if pd.isna(pin):
        return pd.to_timedelta("09:30:00")  # Default fallback

    pin_numeric = pd.to_numeric(pin, errors="coerce")
    if pd.isna(pin_numeric):
        return pd.to_timedelta("09:30:00")  # Default fallback

    schedule = schedule_mapping.get(pin_numeric)
    if schedule == "8:00-17:30":
        return pd.to_timedelta("08:00:00")
    elif schedule == "8:30-18:00":
        return pd.to_timedelta("08:30:00")
    else:
        return pd.to_timedelta("09:30:00")  # Default fallback

# Function to get work end time based on employee schedule
def get_work_end_time(pin, schedule_mapping):
    """Get work end time based on employee ID and schedule mapping."""
    if pd.isna(pin):
        return pd.to_timedelta("19:00:00")  # Default fallback

    pin_numeric = pd.to_numeric(pin, errors="coerce")
    if pd.isna(pin_numeric):
        return pd.to_timedelta("19:00:00")  # Default fallback

    schedule = schedule_mapping.get(pin_numeric)
    if schedule == "8:00-17:30":
        return pd.to_timedelta("17:30:00")
    elif schedule == "8:30-18:00":
        return pd.to_timedelta("18:00:00")
    else:
        return pd.to_timedelta("19:00:00")  # Default fallback

# Function to get employee group based on schedule
def get_employee_group(pin, schedule_mapping):
    """Get employee group (1 or 2) based on schedule."""
    if pd.isna(pin):
        return None

    pin_numeric = pd.to_numeric(pin, errors="coerce")
    if pd.isna(pin_numeric):
        return None

    schedule = schedule_mapping.get(pin_numeric)
    if schedule == "8:00-17:30":
        return 1
    elif schedule == "8:30-18:00":
        return 2
    else:
        return None  # Unknown schedule

# Main processing function
def process_skud_data(
    input_excel,
    directory_excel,
    output_excel,
    csv_file=None,
    comparison_excel="comparison_results.xlsx",
):
    # Read main SKUD data (handle both CSV and Excel files)
    if input_excel.lower().endswith('.csv'):
        # For CSV files, read directly with header=0 (first row is header)
        scud = pd.read_csv(input_excel, header=0)
    else:
        # For Excel files, use the original logic
        sheets = pd.read_excel(input_excel, sheet_name=None)
        sheet_name = list(sheets.keys())[0]  # First sheet
        scud = pd.read_excel(input_excel, sheet_name=sheet_name, header=None)
        scud.columns = scud.iloc[1]  # Header is in row 1
        scud.columns = scud.columns.str.strip()  # Strip spaces from column names
        scud = scud[2:].reset_index(drop=True)  # Skip first two rows

    # Rename columns to Russian names for processing
    rename_dict = {
        "firstInTime": "Время первого входа",
        "lastOutTime": "Время последнего выхода",
        "name": "Имя",
        "lastName": "Фамилия",
        "deptName": "Имя отдела",
        "readerNameIn": "Имя считывателя первого входа",
        "readerNameOut": "Имя считывателя последнего выхода",
        "deptCode": "Код отдела",
        "date": "Дата"
    }
    scud = scud.rename(columns={k: v for k, v in rename_dict.items() if k in scud.columns})

    # Read directory Excel with holidays and intervals
    directory = pd.read_excel(directory_excel, sheet_name=None)
    intervals_df = directory["Интервалы"]
    holidays_df = directory["Выходные"]
    sprinfo_df = directory["СпрФИО"]

    intervals = intervals_df.set_index("Номер")["Интервал"].to_dict()
    holidays = (
        holidays_df[
            "Праздничные дни приходящиеся на рабочие дни и рабочие дни, приходящиеся на выходные"
        ]
        .dropna()
        .astype(str)
        .tolist()
    )

    # Read comparison results for employee schedules and names
    comparison_df = pd.read_excel(comparison_excel, sheet_name="Sheet1")
    # Clean up the id column - convert to numeric, handle NaN
    comparison_df["id"] = pd.to_numeric(comparison_df["id"], errors="coerce")
    # Create schedule mapping based on schedule column
    schedule_mapping = comparison_df.set_index("id")["schedule"].to_dict()

    # Create name mappings from comparison results
    name_mapping = comparison_df.set_index("id")["name"].to_dict()

    # Convert times to datetime first if they are datetime strings, then extract time
    if "Время первого входа" in scud.columns:
        first_in_dt = pd.to_datetime(scud["Время первого входа"], errors="coerce")

        if "Дата" not in scud.columns:
            scud["Дата"] = first_in_dt.dt.strftime("%d.%m.%Y")

        scud["Время первого входа"] = first_in_dt.dt.strftime("%H:%M:%S")
        scud.loc[first_in_dt.isna(), "Время первого входа"] = None
        scud["Время первого входа"] = pd.to_timedelta(scud["Время первого входа"], errors="coerce")

    if "Время последнего выхода" in scud.columns:
        last_out_dt = pd.to_datetime(scud["Время последнего выхода"], errors="coerce")

        scud["Время последнего выхода"] = last_out_dt.dt.strftime("%H:%M:%S")
        scud.loc[last_out_dt.isna(), "Время последнего выхода"] = None
        scud["Время последнего выхода"] = pd.to_timedelta(scud["Время последнего выхода"], errors="coerce")
    
    print("scud.shape =", scud.shape)
    print(scud.head(10))
    print("sprinfo_df.shape =", sprinfo_df.shape)

    # Determine if day is holiday or workday
    if "Дата" in scud.columns:
        scud["Выходной/Рабочий день"] = scud["Дата"].apply(
            lambda x: "Выходной" if is_holiday(x, holidays) else "Рабочий день"
        )
    else:
        # If no date column, assume all working days
        scud["Выходной/Рабочий день"] = "Рабочий день"

    # Add group classification based on employee schedule
    scud["Группа"] = scud["pin"].apply(
        lambda pin: get_employee_group(pin, schedule_mapping)
    )

    # Calculate deviations only if columns exist
    if "Время первого входа" in scud.columns:
        # Apply dynamic work start time based on employee schedule
        scud["Откл по времени первого входа"] = scud.apply(
            lambda row: row["Время первого входа"] - get_work_start_time(row.get("pin"), schedule_mapping)
            if pd.notna(row.get("Время первого входа")) else pd.NaT,
            axis=1
        )
        # Add tolerance for on-time status (within 1 minute)
        tolerance = pd.Timedelta(minutes=1)
        scud["Статус начала дня"] = scud["Откл по времени первого входа"].apply(
            lambda x: "Опоздание" if pd.notna(x) and x > tolerance else "Вовремя"
        )
        # Deviation in minutes
        scud["Отклонение (мин)"] = scud["Откл по времени первого входа"].apply(
            lambda x: x.total_seconds() // 60 if pd.notna(x) else None
        )
        scud["Интервал опоздания"] = scud["Отклонение (мин)"].apply(
            lambda x: get_interval_name(x) if x is not None else None
        )
    else:
        scud["Откл по времени первого входа"] = None
        scud["Статус начала дня"] = None
        scud["Отклонение (мин)"] = None
        scud["Интервал опоздания"] = None

    if "Время последнего выхода" in scud.columns:
        # Apply dynamic work end time based on employee schedule
        scud["Откл по времени посл выхода"] = scud.apply(
            lambda row: row["Время последнего выхода"] - get_work_end_time(row.get("pin"), schedule_mapping)
            if pd.notna(row.get("Время последнего выхода")) else pd.NaT,
            axis=1
        )
        scud["Статус завершения дня"] = scud["Откл по времени посл выхода"].apply(
            lambda x: end_of_day_status(x) if pd.notna(x) else None
        )
    else:
        scud["Откл по времени посл выхода"] = None
        scud["Статус завершения дня"] = None

    # Duration at work
    if "Время первого входа" in scud.columns and "Время последнего выхода" in scud.columns:
        scud["Длительность нахождения на работе"] = scud["Время последнего выхода"] - scud["Время первого входа"]
    else:
        scud["Длительность нахождения на работе"] = None

    # Now format all time-related columns to strings
    if "Время первого входа" in scud.columns:
        scud["Время первого входа"] = scud["Время первого входа"].astype(str).str.split().str[-1]
        scud["Откл по времени первого входа"] = scud["Откл по времени первого входа"].abs().astype(str).str.split().str[-1]

    if "Время последнего выхода" in scud.columns:
        scud["Время последнего выхода"] = scud["Время последнего выхода"].astype(str).str.split().str[-1]
        scud["Откл по времени посл выхода"] = scud["Откл по времени посл выхода"].abs().astype(str).str.split().str[-1]

    if "Длительность нахождения на работе" in scud.columns and scud["Длительность нахождения на работе"].notna().any():
        scud["Длительность нахождения на работе"] = scud["Длительность нахождения на работе"].astype(str).str.split().str[-1]

    # Final columns (excluding names, schedule and position which will be added after merge)
    final_columns = [
        "pin",
        "Имя считывателя первого входа",
        "Дата",
        "Время первого входа",
        "Имя считывателя последнего выхода",
        "Время последнего выхода",
        "Код отдела",
        "Имя отдела",
        "Выходной/Рабочий день",
        "Группа",
        "Статус начала дня",
        "Откл по времени первого входа",
        "Статус завершения дня",
        "Откл по времени посл выхода",
        "Длительность нахождения на работе",
        "Статус по табелю",
        "Интервал опоздания"
    ]
    final_columns = [c for c in final_columns if c in scud.columns]
    result = scud[final_columns].copy()

    # Merge all employee data from comparison_results.xlsx by employee ID
    # Convert pin to numeric for matching with comparison_df id column
    result["pin_numeric"] = pd.to_numeric(result["pin"], errors="coerce")

    # Merge with comparison data to get all employee information
    result = result.merge(
        comparison_df[["id", "name", "schedule", "Position"]],
        left_on="pin_numeric",
        right_on="id",
        how="left"
    )

    # Update columns with data from comparison_results.xlsx (main source)
    result["ФИО"] = result["name"]  # Full name (ФИО) from comparison_results.xlsx

    # Create ФИ (Last Name + First Name) from full name
    def extract_fi(full_name):
        if pd.isna(full_name):
            return None
        parts = str(full_name).strip().split()
        if len(parts) >= 2:
            return f"{parts[0]} {parts[1]}"  # Last name + First name
        return full_name

    result["ФИ"] = result["name"].apply(extract_fi)  # ФИ (Last Name + First Name) from comparison_results.xlsx
    result["schedule"] = result["schedule"]  # Schedule from comparison_results.xlsx
    result["position"] = result["Position"]  # Position from comparison_results.xlsx

    # Drop temporary columns
    result = result.drop(columns=["pin_numeric", "id", "name", "Position"], errors="ignore")

    # Remove duplicates based on key columns (pin, date, times)
    print(f"Records before duplicate removal: {len(result)}")
    result = result.drop_duplicates(subset=['pin', 'Дата', 'Время первого входа', 'Время последнего выхода'], keep='first')
    print(f"Records after duplicate removal: {len(result)}")

    # Filter out records with specific department names
    departments_to_remove = [
        "НУХ прочие",
        "АО НУХ",
        "Байтерек",
        "АО НУХ\nБайтерек",
        "Руководство",
        "НИХ Прочие",
        "НИХ прочие",
    ]
    if "Имя отдела" in result.columns:
        print(f"Records before department filtering: {len(result)}")
        result = result[~result["Имя отдела"].isin(departments_to_remove)]
        print(f"Records after department filtering: {len(result)}")

    # Save to Excel
    result.to_excel(output_excel, index=False)
    print(f"Файл {output_excel} успешно сохранён!")

# Example usage (adjust paths as needed)
if __name__ == "__main__":
    input_file = "/Users/abdr/Dev/work/skud/SKUDCode/skud_holding_202602060857.csv"  # or "скуд/skud_holding_202508251053.xlsx"
    directory_file = "ФИО.xlsx"
    output_file = "output.xlsx"  # Save to current directory
#    csv_file = "скуд/employees_attendance_2025082512042csv"  # optional

    process_skud_data(input_file, directory_file, output_file, None)
