"""
SQLite 存储层：把每次上传统计的结果落库，便于做历史对比与问题趋势分析。
"""
import sqlite3
import json
from datetime import datetime

DB_PATH = "tickets.db"


def get_conn(db_path: str = DB_PATH) -> sqlite3.Connection:
    conn = sqlite3.connect(db_path)
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS stats_records (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            upload_time TEXT,
            filename TEXT,
            stat_key TEXT,
            stat_value TEXT
        )
        """
    )
    conn.commit()
    return conn


def save_stats(conn: sqlite3.Connection, filename: str, stats: dict):
    """把一次统计结果按 key-value 存入数据库。"""
    ts = datetime.now().isoformat(timespec="seconds")
    cur = conn.cursor()
    for k, v in stats.items():
        cur.execute(
            "INSERT INTO stats_records (upload_time, filename, stat_key, stat_value) VALUES (?,?,?,?)",
            (ts, filename, k, json.dumps(v, ensure_ascii=False)),
        )
    conn.commit()


def latest_stats(conn: sqlite3.Connection, stat_key: str):
    """取最近一次某维度的统计结果（用于历史对比演示）。"""
    cur = conn.cursor()
    cur.execute(
        "SELECT stat_value FROM stats_records WHERE stat_key=? ORDER BY id DESC LIMIT 1",
        (stat_key,),
    )
    row = cur.fetchone()
    return json.loads(row[0]) if row else None
