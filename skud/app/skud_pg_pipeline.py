import csv
import os
import sys
from datetime import date, timedelta
from pathlib import Path
from .load_to_postgres import load_excel_to_postgres
import uuid


def load_env_if_available():
    try:
        from dotenv import load_dotenv
    except Exception:
        return
    load_dotenv()


def build_pg_dsn():
    database_url = os.getenv("DATABASE_URL")
    if database_url:
        return database_url

    host = os.getenv("PGHOST")
    port = os.getenv("PGPORT", "5432")
    dbname = os.getenv("PGDATABASE")
    user = os.getenv("PGUSER")
    password = os.getenv("PGPASSWORD")

    missing = [k for k, v in {
        "PGHOST": host,
        "PGDATABASE": dbname,
        "PGUSER": user,
        "PGPASSWORD": password,
    }.items() if not v]
    if missing:
        raise RuntimeError(
            "Missing .env variables: " + ", ".join(missing)
        )

    return f"host={host} port={port} dbname={dbname} user={user} password={password}"


def resolve_path(path_value, base_dir):
    if not path_value:
        return None
    path_obj = Path(path_value)
    if path_obj.is_absolute():
        return str(path_obj)
    return str(base_dir / path_obj)


def fetch_skud_holding(target_date: date | None = None, output_csv: str | Path | None = None) -> Path:
    load_env_if_available()

    docker_dir = Path(__file__).resolve().parent
    data_dir = Path(os.getenv("RAW_DIR", "/data/raw"))
    data_dir.mkdir(parents=True, exist_ok=True)

    try:
        import psycopg2
    except Exception:
        print("Missing dependency: psycopg2. Install with: pip install psycopg2-binary")
        sys.exit(1)

    dsn = build_pg_dsn()

    target_date = target_date or (date.today() - timedelta(days=1))
    sql = """
        SELECT *
        FROM org_monitoring.skud_holding sh
        WHERE sh."firstInTime"::date = %s
    """

    if output_csv:
        output_file = Path(output_csv)
    else:
        output_file = resolve_path(
            os.getenv("OUTPUT_CSV", data_dir / "skud_holding_yesterday.csv"),
            docker_dir,
        )

    with psycopg2.connect(dsn) as conn:
        with conn.cursor() as cur:
            cur.execute(sql, (target_date,))
            rows = cur.fetchall()
            columns = [desc[0] for desc in cur.description] if cur.description else []

    with open(output_file, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        if columns:
            writer.writerow(columns)
        writer.writerows(rows)

    print(f"Saved {len(rows)} rows to {output_file}")
    return Path(output_file)


def run_pipeline(target_date: date | None = None, output_csv: str | Path | None = None, output_excel: str | Path | None = None) -> tuple[Path, Path]:
    """Fetch → process → produce Excel; returns (csv_path, excel_path).

    If output_csv points to an existing file, reuse it instead of fetching.
    """
    docker_dir = Path(__file__).resolve().parent
    processed_dir = Path(os.getenv("PROCESSED_DIR", "/data/processed"))
    processed_dir.mkdir(parents=True, exist_ok=True)

    if output_csv and Path(output_csv).exists():
        csv_path = Path(output_csv)
    else:
        csv_path = fetch_skud_holding(target_date=target_date, output_csv=output_csv)

    directory_file = resolve_path(
        os.getenv("DIRECTORY_FILE", docker_dir / "reference_data.xlsx"),
        docker_dir,
    )
    output_excel = resolve_path(
        os.getenv("OUTPUT_EXCEL", output_excel or processed_dir / "output.xlsx"),
        docker_dir,
    )
    comparison_excel = resolve_path(
        os.getenv("COMPARISON_FILE", docker_dir / "employee_schedule_map.xlsx"),
        docker_dir,
    )

    from .skud_processor import process_skud_data

    process_skud_data(
        str(csv_path),
        directory_file,
        output_excel,
        None,
        comparison_excel=comparison_excel,
    )
    return Path(csv_path), Path(output_excel)

def main():
    target_date = date.today() - timedelta(days=1)

    csv_path, excel_path = run_pipeline(target_date=target_date)

    run_id = str(uuid.uuid4())

    load_excel_to_postgres(
        excel_path=excel_path,
        report_date=target_date,
        run_id=run_id
    )


if __name__ == "__main__":
    main()
