from __future__ import annotations

import os
from pathlib import Path

import pandas as pd
from sqlalchemy import create_engine, text


def build_target_db_url() -> str:
    database_url = os.getenv("TARGET_DATABASE_URL")
    if database_url:
        return database_url

    host = os.getenv("TARGET_PGHOST")
    port = os.getenv("TARGET_PGPORT", "5432")
    dbname = os.getenv("TARGET_PGDATABASE")
    user = os.getenv("TARGET_PGUSER")
    password = os.getenv("TARGET_PGPASSWORD")

    missing = [
        k for k, v in {
            "TARGET_PGHOST": host,
            "TARGET_PGDATABASE": dbname,
            "TARGET_PGUSER": user,
            "TARGET_PGPASSWORD": password,
        }.items() if not v
    ]
    if missing:
        raise RuntimeError("Missing target DB env vars: " + ", ".join(missing))

    return f"postgresql+psycopg2://{user}:{password}@{host}:{port}/{dbname}"


def load_excel_to_postgres(
    excel_path: str | Path,
    report_date,
    run_id: str,
    table_name: str = "skud_attendance_result",
    schema: str = "public",
) -> int:
    df = pd.read_excel(excel_path)

    df["report_date"] = str(report_date)
    df["run_id"] = run_id

    db_url = build_target_db_url()
    engine = create_engine(db_url)

    create_table_sql = f'''
    CREATE TABLE IF NOT EXISTS {schema}.{table_name} (
        id BIGSERIAL PRIMARY KEY,
        pin TEXT,
        "Имя считывателя первого входа" TEXT,
        "Дата" TEXT,
        "Время первого входа" TEXT,
        "Имя считывателя последнего выхода" TEXT,
        "Время последнего выхода" TEXT,
        "Код отдела" TEXT,
        "Имя отдела" TEXT,
        "Выходной/Рабочий день" TEXT,
        "Группа" TEXT,
        "Статус начала дня" TEXT,
        "Откл по времени первого входа" TEXT,
        "Статус завершения дня" TEXT,
        "Откл по времени посл выхода" TEXT,
        "Длительность нахождения на работе" TEXT,
        "Статус по табелю" TEXT,
        "Интервал опоздания" TEXT,
        "ФИО" TEXT,
        "ФИ" TEXT,
        schedule TEXT,
        position TEXT,
        report_date DATE,
        run_id TEXT,
        created_at TIMESTAMP DEFAULT NOW()
    );
    '''

    with engine.begin() as conn:
        conn.execute(text(create_table_sql))

    df.to_sql(
        name=table_name,
        con=engine,
        schema=schema,
        if_exists="append",
        index=False,
        method="multi",
        chunksize=1000,
    )

    return len(df)