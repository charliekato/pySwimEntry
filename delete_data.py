#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
大会データ削除
Usage:
    python delete_data.py 43
"""
from __future__ import annotations

import argparse
import sys
import pyodbc

CONNECTION_STR = (
    "DRIVER={ODBC Driver 18 for SQL Server};"
    "SERVER=localhost;"
    "DATABASE=sw;"
    "Trusted_Connection=yes;"
    "TrustServerCertificate=yes;"
)

TABLES = ("選手", "エントリー", "所属", "リレーチーム", "記録", "ラップ")


def delete_data(tournament_no: int) -> dict[str, int]:
    # 明示的な BEGIN / COMMIT / ROLLBACK を使うため autocommit=True。
    connection = pyodbc.connect(CONNECTION_STR, autocommit=True)
    cursor = connection.cursor()
    deleted: dict[str, int] = {}

    try:
        cursor.execute("BEGIN TRANSACTION")

        for table in TABLES:
            cursor.execute(
                f"DELETE FROM [{table}] WHERE [大会番号] = ?",
                tournament_no,
            )
            deleted[table] = max(cursor.rowcount, 0)

        # COMMIT前に対象大会のデータが残っていないことを確認する。
        remaining: dict[str, int] = {}
        for table in TABLES:
            cursor.execute(
                f"SELECT COUNT(*) FROM [{table}] WHERE [大会番号] = ?",
                tournament_no,
            )
            remaining[table] = int(cursor.fetchone()[0])

        not_deleted = {name: count for name, count in remaining.items() if count}
        if not_deleted:
            details = ", ".join(
                f"{name}: {count}件" for name, count in not_deleted.items()
            )
            raise RuntimeError(f"削除後もデータが残っています。{details}")

        cursor.execute("COMMIT TRANSACTION")
        return deleted

    except Exception:
        try:
            cursor.execute("IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION")
        except Exception:
            pass
        raise
    finally:
        cursor.close()
        connection.close()


def main() -> int:
    parser = argparse.ArgumentParser(
        description="大会番号を指定して登録データを削除します。"
    )
    parser.add_argument("tournament_no", type=int, help="削除する大会番号")
    args = parser.parse_args()

    if not 1 <= args.tournament_no <= 32767:
        print(
            "エラー: 大会番号はsmallintの範囲（1～32767）で指定してください。",
            file=sys.stderr,
        )
        return 1

    try:
        deleted = delete_data(args.tournament_no)
        print(f"大会番号 {args.tournament_no} のデータを削除しました。")
        for table in TABLES:
            print(f"  {table}: {deleted.get(table, 0)} 件")
        return 0
    except Exception as exc:
        print(f"削除失敗: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
