#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Swim Entry backend
Excelエントリーシートを読み込み、SQL Server の sw データベースへ登録する。

Usage:
    python swim_entry.py --tournament-no 39 --directory "C:\\entries"
"""

from __future__ import annotations

import argparse
import re
import sys
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any

import pyodbc
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter


CONNECTION_STR = (
    "DRIVER={ODBC Driver 18 for SQL Server};"
    "SERVER=localhost;"
    "DATABASE=sw;"
    "Trusted_Connection=yes;"
    "TrustServerCertificate=yes;"
)

# Excelの種目名に含まれる距離・種目の対応
DISTANCE_CODES = {
    25: 1,
    50: 2,
    100: 3,
    200: 4,
    400: 5,
    800: 6,
    1500: 7,
}

STYLE_CODES = {
    "自由形": 1,
    "背泳ぎ": 2,
    "平泳ぎ": 3,
    "バタフライ": 4,
    "個人メドレー": 5,
    "フリーリレー": 6,
    "メドレーリレー": 7,
}

# Excelヘッダー
REQUIRED_HEADERS = [
    "氏名", "ﾌﾘｶﾞﾅ", "所属", "所属カナ", "性別",
    "生年月日", "クラス", "種目1", "エントリータイム1",
    "種目2", "エントリータイム2",
]


@dataclass
class Entry:
    event_code: int
    distance_code: int
    time_text: str
    class_code: int


@dataclass
class Swimmer:
    athlete_no: int
    gender_code: int
    school_code: int
    grade: int
    name: str
    kana: str
    belonging_no: int
    belonging_name: str
    belonging_kana: str
    birthday: str
    entries: list[Entry]


@dataclass
class RelayTeam:
    team_no: int
    school_code: int
    name: str
    kana: str
    belonging_no: int
    class_code: int
    event_code: int
    distance_code: int
    gender_code: int
    time_text: str


def log_error(errors: list[str], filename: str, row_no: int | str, message: str) -> None:
    errors.append(f"{filename} / {row_no}行目: {message}")


def _defined_range(workbook, name: str):
    """ブック定義名、またはシート定義名を取得する。"""
    defined = workbook.defined_names.get(name)
    if defined is not None:
        return defined

    for ws in workbook.worksheets:
        defined = ws.defined_names.get(name)
        if defined is not None:
            return defined

    raise ValueError(f'Excelに名前付き範囲 "{name}" がありません。')


def named_range_values(workbook, name: str) -> list[list[Any]]:
    """名前付き範囲を2次元リストとして返す。複数エリアにも対応。"""
    defined = _defined_range(workbook, name)
    result: list[list[Any]] = []

    try:
        destinations = list(defined.destinations)
    except Exception as exc:
        raise ValueError(f'名前付き範囲 "{name}" の参照先を取得できません: {exc}')

    for sheet_name, cell_range in destinations:
        if sheet_name not in workbook.sheetnames:
            continue
        ws = workbook[sheet_name]
        for row in ws[cell_range]:
            if not isinstance(row, tuple):
                row = (row,)
            result.append([cell.value for cell in row])

    if not result:
        raise ValueError(f'名前付き範囲 "{name}" が空です。')
    return result


def read_allowed_events(workbook) -> set[str]:
    rows = named_range_values(workbook, "個人種目")
    allowed = set()

    for row in rows:
        for value in row:
            if value is None:
                continue
            item = str(value).strip()
            if item:
                allowed.add(item)

    return allowed


def read_class_table(workbook) -> dict[str, int]:
    rows = named_range_values(workbook, "classTable")
    result: dict[str, int] = {}

    for row in rows:
        if len(row) < 2 or row[0] is None or row[1] is None:
            continue
        try:
            result[str(row[0]).strip()] = int(row[1])
        except (TypeError, ValueError):
            continue

    if not result:
        raise ValueError('名前付き範囲 "classTable" からクラス表を読み取れません。')
    return result


def normalize_text(value: Any) -> str:
    if value is None:
        return ""
    return str(value).strip()


def normalize_birthday(value: Any) -> str:
    if value is None or value == "":
        return ""
    if isinstance(value, (datetime, date)):
        return value.strftime("%Y/%m/%d")

    text = str(value).strip()
    # 文字列の日付も yyyy/mm/dd に統一
    m = re.fullmatch(r"(\d{4})[/-](\d{1,2})[/-](\d{1,2})", text)
    if m:
        return f"{int(m.group(1)):04d}/{int(m.group(2)):02d}/{int(m.group(3)):02d}"
    return text


def parse_event(event_text: str) -> tuple[int, int]:
    """'50m自由形' から (種目コード, 距離コード) を返す。"""
    text = event_text.strip().replace(" ", "").replace("　", "")
    m = re.fullmatch(r"(\d+)\s*m(.+)", text)
    if not m:
        raise ValueError(f"種目名を解析できません: {event_text}")

    distance = int(m.group(1))
    style = m.group(2)

    if distance not in DISTANCE_CODES:
        raise ValueError(f"未対応の距離です: {distance}m")
    if style not in STYLE_CODES:
        raise ValueError(f"未対応の種目です: {style}")

    return STYLE_CODES[style], DISTANCE_CODES[distance]


def format_entry_time(value: Any) -> str:
    """
    Excelの整数値を mm:ss.xx 相当の文字列にする。
    例: 12345 -> '1:23.45', 5678 -> '56.78'
    """
    if value is None or str(value).strip() == "":
        return ""

    try:
        number = int(float(value))
    except (TypeError, ValueError):
        raise ValueError(f"エントリータイムが整数ではありません: {value}")

    if number < 0:
        raise ValueError(f"エントリータイムが負数です: {value}")

    hundredths = number % 100
    total_seconds = number // 100
    seconds = total_seconds % 60
    minutes = total_seconds // 60

    if minutes:
        text = f"{minutes}:{seconds:02d}.{hundredths:02d}"
    else:
        text = f"{seconds}.{hundredths:02d}"

    return text.rjust(9)


def get_header_map(ws) -> dict[str, int]:
    headers = {}
    for col, value in enumerate(next(ws.iter_rows(min_row=1, max_row=1, values_only=True)), start=1):
        if value is not None:
            headers[str(value).strip()] = col

    missing = [h for h in REQUIRED_HEADERS if h not in headers]
    if missing:
        raise ValueError("必要なヘッダーがありません: " + ", ".join(missing))
    return headers


def cell_value(row, headers: dict[str, int], header: str):
    return row[headers[header] - 1]


SCHOOL_TYPE_CODES = {
    "小": 1,
    "中": 2,
    "高": 3,
    "大": 4,
    "一般": 5,
    "専": 6,
}


def get_school_code_and_grade(
    row, headers: dict[str, int], filename: str, row_no: int, errors: list[str]
) -> tuple[int, int]:
    """学種・学年を取得する。学種列なし／空欄は一般(5)として扱う。"""
    if "学種" not in headers:
        return 5, 0

    school_type = normalize_text(cell_value(row, headers, "学種"))
    if not school_type:
        return 5, 0

    if school_type not in SCHOOL_TYPE_CODES:
        log_error(errors, filename, row_no, f"学種が不正です: {school_type}")
        return 5, 0

    school_code = SCHOOL_TYPE_CODES[school_type]
    grade = 0
    if school_code in (1, 2, 3, 4, 6) and "学年" in headers:
        grade_value = normalize_text(cell_value(row, headers, "学年"))
        if grade_value:
            try:
                grade = int(float(grade_value))
            except ValueError:
                log_error(errors, filename, row_no, f"学年が数字ではありません: {grade_value}")
                grade = 0
    return school_code, grade


def read_workbook(
    path: Path,
    tournament_no: int,
    allowed_events: set[str],
    class_table: dict[str, int],
    belonging_numbers: dict[str, int],
    belonging_kana_map: dict[str, str],
    next_athlete_no: int,
    errors: list[str],
) -> tuple[list[Swimmer], int]:
    wb = load_workbook(path, data_only=True, read_only=False)
    try:
        ws = wb["個人種目"]
        headers = get_header_map(ws)
        swimmers: list[Swimmer] = []

        for row_no in range(2, ws.max_row + 1):
            row = [ws.cell(row=row_no, column=col).value for col in range(1, ws.max_column + 1)]

            # 行全体が空白なら、そこでデータ終了
            if all(value is None or str(value).strip() == "" for value in row):
                break

            name = normalize_text(cell_value(row, headers, "氏名"))
            kana = normalize_text(cell_value(row, headers, "ﾌﾘｶﾞﾅ"))
            belonging = normalize_text(cell_value(row, headers, "所属"))
            belonging_kana_text = normalize_text(cell_value(row, headers, "所属カナ"))
            gender = normalize_text(cell_value(row, headers, "性別"))
            birthday = normalize_birthday(cell_value(row, headers, "生年月日"))
            class_name = normalize_text(cell_value(row, headers, "クラス"))
            school_code, grade = get_school_code_and_grade(
                row, headers, path.name, row_no, errors
            )

            if not name:
                ##log_error(errors, path.name, row_no, "氏名が空欄のため、この行をスキップしました。")
                break
            if gender not in ("男", "女"):
                log_error(errors, path.name, row_no, f"性別が不正です: {gender}")
                continue
            if not belonging:
                log_error(errors, path.name, row_no, "所属が空欄のため、この行をスキップしました。")
                continue
            if class_name not in class_table:
                log_error(errors, path.name, row_no, f"classTableにクラスがありません: {class_name}")
                continue

            if belonging not in belonging_numbers:
                belonging_numbers[belonging] = len(belonging_numbers) + 1
            belonging_no = belonging_numbers[belonging]

            # 所属テーブル用のカナは、最初に読み込んだ選手の値を使う。
            if belonging not in belonging_kana_map:
                belonging_kana_map[belonging] = belonging_kana_text

            entries: list[Entry] = []
            for suffix in ("1", "2"):
                event_text = normalize_text(cell_value(row, headers, f"種目{suffix}"))
                time_value = cell_value(row, headers, f"エントリータイム{suffix}")

                if not event_text:
                    continue

                if event_text not in allowed_events:
                    log_error(
                        errors, path.name, row_no,
                        f"個人種目にない種目です: {event_text}（このエントリーは登録しません）"
                    )
                    continue

                try:
                    event_code, distance_code = parse_event(event_text)
                    time_text = format_entry_time(time_value)
                    if not time_text:
                        raise ValueError("エントリータイムが空欄です")
                    entries.append(
                        Entry(
                            event_code=event_code,
                            distance_code=distance_code,
                            time_text=time_text,
                            class_code=class_table[class_name],
                        )
                    )
                except ValueError as exc:
                    log_error(errors, path.name, row_no, str(exc))

            swimmer = Swimmer(
                athlete_no=next_athlete_no,
                gender_code=1 if gender == "男" else 2,
                school_code=school_code,
                grade=grade,
                name=name,
                kana=kana,
                belonging_no=belonging_no,
                belonging_name=belonging,
                belonging_kana=belonging_kana_text,
                birthday=birthday,
                entries=entries,
            )
            swimmers.append(swimmer)
            next_athlete_no += 1

        return swimmers, next_athlete_no
    finally:
        wb.close()


def get_relay_belonging_no(team_name: str,
                           belonging_numbers: dict[str, int]) -> int:
    """チーム名末尾のA～Dを除いた所属名で所属番号を検索する。"""
    base_name = re.sub(r"[A-D]$", "", team_name.strip())
    return belonging_numbers.get(base_name, 0)


def read_relay_workbook(
    path: Path,
    class_table: dict[str, int],
    belonging_numbers: dict[str, int],
    next_team_no: int,
    errors: list[str],
) -> tuple[list[RelayTeam], int]:
    """「リレー種目」シートを読み込む。シートがなければ空リストを返す。"""
    wb = load_workbook(path, data_only=True, read_only=False)
    try:
        if "リレー種目" not in wb.sheetnames:
            return [], next_team_no

        ws = wb["リレー種目"]
        headers = {}
        for col, value in enumerate(
            next(ws.iter_rows(min_row=1, max_row=1, values_only=True)), start=1
        ):
            if value is not None:
                headers[str(value).strip()] = col

        required = ["チーム名", "ﾌﾘｶﾞﾅ", "性別", "クラス", "種目", "エントリータイム"]
        missing = [header for header in required if header not in headers]
        if missing:
            raise ValueError("リレー種目シートに必要なヘッダーがありません: "
                             + ", ".join(missing))

        teams: list[RelayTeam] = []
        for row_no in range(2, ws.max_row + 1):
            row = [ws.cell(row=row_no, column=col).value
                   for col in range(1, ws.max_column + 1)]
            if all(value is None or str(value).strip() == "" for value in row):
                break

            def get_value(header: str) -> Any:
                return row[headers[header] - 1]

            team_name = normalize_text(get_value("チーム名"))
            if not team_name:
                break

            kana = normalize_text(get_value("ﾌﾘｶﾞﾅ"))
            gender_text = normalize_text(get_value("性別"))
            class_name = normalize_text(get_value("クラス"))
            event_text = normalize_text(get_value("種目"))
            time_value = get_value("エントリータイム")
            school_code, _grade = get_school_code_and_grade(
                row, headers, path.name, row_no, errors
            )

            gender_map = {"男": 1, "男子": 1, "女": 2, "女子": 2, "混合": 3}
            if gender_text not in gender_map:
                log_error(errors, path.name, row_no,
                          f"リレーの性別が不正です: {gender_text}")
                continue
            if class_name not in class_table:
                log_error(errors, path.name, row_no,
                          f"classTableにクラスがありません: {class_name}")
                continue

            try:
                event_code, distance_code = parse_event(event_text)
                if event_code not in (6, 7):
                    raise ValueError(f"リレー種目ではありません: {event_text}")
                time_text = format_entry_time(time_value)
                if not time_text:
                    raise ValueError("エントリータイムが空欄です")
            except ValueError as exc:
                log_error(errors, path.name, row_no, str(exc))
                continue

            teams.append(RelayTeam(
                team_no=next_team_no,
                school_code=school_code,
                name=team_name,
                kana=kana,
                belonging_no=get_relay_belonging_no(team_name, belonging_numbers),
                class_code=class_table[class_name],
                event_code=event_code,
                distance_code=distance_code,
                gender_code=gender_map[gender_text],
                time_text=time_text,
            ))
            next_team_no += 1

        return teams, next_team_no
    finally:
        wb.close()


def insert_data(connection, tournament_no: int, swimmers: list[Swimmer],
                relay_teams: list[RelayTeam],
                belonging_numbers: dict[str, int], belonging_kana: dict[str, str]) -> None:
    cursor = connection.cursor()

    # 所属番号は大会内で一意。Excelに最初に出現した順番で登録する。
    for name, belonging_no in sorted(belonging_numbers.items(), key=lambda item: item[1]):
        cursor.execute(
            """
            INSERT INTO [所属] (
                [大会番号], [所属番号], [所属名], [所属名カナ],
                [所属名英字], [所属名正式], [登録団体], [ポイント対象外]
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """,
            tournament_no, belonging_no, name, belonging_kana.get(name, ""),
            "", "", "", 0
        )

    for swimmer in swimmers:
        cursor.execute(
            """
            INSERT INTO [選手] (
                [大会番号], [選手番号], [性別コード], [氏名], [氏名カナ],
                [氏名英字], [国籍], [所属番号１], [所属番号２], [所属番号３],
                [所属名称１], [所属名称２], [所属名称３],
                [所属名称１カナ], [所属名称２カナ], [所属名称３カナ],
                [所属名称１英字], [所属名称２英字], [所属名称３英字],
                [所属名称１正式], [所属名称２正式], [所属名称３正式],
                [主所属], [学校コード], [学年], [生年月日], [団体番号],
                [登録団体], [WJ対象]
            ) VALUES (
                ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?,
                ?, ?, ?, ?, ?, ?, ?, ?, ?
            )
            """,
            tournament_no, swimmer.athlete_no, swimmer.gender_code,
            swimmer.name, swimmer.kana, "", "",
            swimmer.belonging_no, 0, 0,
            swimmer.belonging_name, "", "",
            swimmer.belonging_kana, "", "",
            "", "", "",
            "", "", "",
            4, swimmer.school_code, swimmer.grade, swimmer.birthday, 25, "", 0
        )

        for entry in swimmer.entries:
            cursor.execute(
                """
                INSERT INTO [エントリー] (
                    [大会番号], [種目コード], [距離コード], [選手番号],
                    [エントリータイム], [新記録判定クラス],
                    [標準記録判定クラス], [不参加], [オープン]
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                tournament_no, entry.event_code, entry.distance_code,
                swimmer.athlete_no, entry.time_text, entry.class_code,
                entry.class_code, 0, 0
            )



    for team in relay_teams:
        cursor.execute(
            """
            INSERT INTO [リレーチーム] (
                [大会番号], [チーム番号], [チーム名], [チーム名カナ],
                [チーム名英字], [国籍], [所属番号], [加盟団体番号],
                [登録団体], [学校コード], [団体番号],
                [新記録判定クラス], [標準記録判定クラス],
                [種目コード], [距離コード], [性別コード],
                [エントリータイム], [不参加], [オープン],
                [ポイント対象外], [年齢区分], [WJ対象]
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            tournament_no, team.team_no, team.name, team.kana,
            "", "", team.belonging_no, 0, "", team.school_code, 0,
            team.class_code, team.class_code,
            team.event_code, team.distance_code, team.gender_code,
            team.time_text, 0, 0, 0, 0, 0
        )


def create_summary_report(folder: Path, summaries: list[dict[str, Any]]) -> Path:
    """Excelファイルごとの参加人数・個人種目数・リレー種目数をsummary.xlsxに出力する。"""
    report_dir = folder / "report"
    report_dir.mkdir(parents=True, exist_ok=True)
    output_path = report_dir / "summary.xlsx"

    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    headers = [
        "excel file 名", "参加人数男子", "参加人数女子", "参加人数計",
        "種目数男子", "種目数女子", "種目数計", "リレー種目",
    ]
    ws.append(headers)

    total = [0] * 7
    for item in summaries:
        male_count = item["male_count"]
        female_count = item["female_count"]
        male_events = item["male_events"]
        female_events = item["female_events"]
        relay_events = item.get("relay_events", 0)
        values = [
            item["filename"], male_count, female_count,
            male_count + female_count, male_events, female_events,
            male_events + female_events, relay_events,
        ]
        ws.append(values)
        for i, value in enumerate(values[1:]):
            total[i] += value

    ws.append(["合計", *total])
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    total_fill = PatternFill("solid", fgColor="D9EAF7")
    thin_gray = Side(style="thin", color="D9E1F2")

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = Border(bottom=Side(style="medium", color="FFFFFF"))

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for cell in row:
            cell.border = Border(bottom=thin_gray)
            if cell.column > 1:
                cell.alignment = Alignment(horizontal="right")

    for cell in ws[ws.max_row]:
        cell.fill = total_fill
        cell.font = Font(bold=True)

    ws.freeze_panes = "B2"
    ws.auto_filter.ref = f"A1:H{ws.max_row - 1}"
    ws.row_dimensions[1].height = 24
    ws.column_dimensions["A"].width = 58
    for col in range(2, 9):
        ws.column_dimensions[get_column_letter(col)].width = 14

    wb.save(output_path)
    wb.close()
    return output_path


def run_import(tournament_no: int, directory: str) -> tuple[int, int, list[str]]:
    folder = Path(directory)
    if not folder.is_dir():
        raise ValueError(f"Directoryが存在しません: {directory}")

    files = sorted(
        [p for p in folder.iterdir()
         if p.is_file() and p.suffix.lower() in (".xlsx", ".xlsm")
         and not p.name.startswith("~$")],
        key=lambda p: p.name.lower()
    )
    if not files:
        raise ValueError("指定DirectoryにExcelファイル（.xlsx / .xlsm）がありません。")

    first_wb = load_workbook(files[0], data_only=True, read_only=False)
    try:
        allowed_events = read_allowed_events(first_wb)
        class_table = read_class_table(first_wb)
    finally:
        first_wb.close()

    errors: list[str] = []
    belonging_numbers: dict[str, int] = {}
    belonging_kana_map: dict[str, str] = {}
    all_swimmers: list[Swimmer] = []
    file_summaries: list[dict[str, Any]] = []
    next_athlete_no = 1

    # 先に全ファイルの個人種目を読み、所属番号を確定する。
    for path in files:
        print(f"読み込み中（個人種目）: {path.name}")
        try:
            swimmers, next_athlete_no = read_workbook(
                path, tournament_no, allowed_events, class_table,
                belonging_numbers, belonging_kana_map, next_athlete_no, errors
            )
            all_swimmers.extend(swimmers)
            male_swimmers = [x for x in swimmers if x.gender_code == 1]
            female_swimmers = [x for x in swimmers if x.gender_code == 2]
            file_summaries.append({
                "filename": path.name,
                "male_count": len(male_swimmers),
                "female_count": len(female_swimmers),
                "male_events": sum(len(x.entries) for x in male_swimmers),
                "female_events": sum(len(x.entries) for x in female_swimmers),
                "relay_events": 0,
            })
        except Exception as exc:
            log_error(errors, path.name, "-", f"個人種目シートを読み込めません: {exc}")
            file_summaries.append({
                "filename": path.name, "male_count": 0, "female_count": 0,
                "male_events": 0, "female_events": 0, "relay_events": 0,
            })

    # 全所属が確定してからリレーを読み込む。
    all_relay_teams: list[RelayTeam] = []
    next_team_no = 1
    for index, path in enumerate(files):
        print(f"読み込み中（リレー種目）: {path.name}")
        try:
            teams, next_team_no = read_relay_workbook(
                path, class_table, belonging_numbers, next_team_no, errors
            )
            all_relay_teams.extend(teams)
            file_summaries[index]["relay_events"] = len(teams)
        except Exception as exc:
            log_error(errors, path.name, "-", f"リレー種目シートを読み込めません: {exc}")

    if not all_swimmers and not all_relay_teams:
        message = [
            "登録できる選手データ・リレーチームデータがありません。",
            "SQLへの登録は行いません。", "",
            "--- 読み込みエラー詳細 ---",
        ]
        message.extend(errors)
        raise ValueError("\\n".join(message))

    connection = pyodbc.connect(CONNECTION_STR)
    try:
        insert_data(connection, tournament_no, all_swimmers, all_relay_teams,
                    belonging_numbers, belonging_kana_map)
        connection.commit()
    except Exception:
        connection.rollback()
        raise
    finally:
        connection.close()

    try:
        report_path = create_summary_report(folder, file_summaries)
        print(f"サマリー作成: {report_path}")
    except Exception as exc:
        print(f"警告: summary.xlsx を作成できませんでした: {exc}", file=sys.stderr)

    return len(all_swimmers), len(all_relay_teams), errors


def main() -> int:
    parser = argparse.ArgumentParser(description="Swim Entry Excel import")
    parser.add_argument("--tournament-no", type=int, required=True, help="大会番号")
    parser.add_argument("--directory", required=True, help="Excelファイル格納Directory")
    args = parser.parse_args()

    if not 1 <= args.tournament_no <= 32767:
        print("エラー: 大会番号はsmallintの範囲（1～32767）で指定してください。", file=sys.stderr)
        return 1

    try:
        swimmer_count, relay_count, errors = run_import(args.tournament_no, args.directory)
        print()
        print(f"登録完了: 選手 {swimmer_count} 名、リレーチーム {relay_count} チーム")
        print(f"エラー: {len(errors)} 件")
        if errors:
            print("\n--- エラー一覧 ---")
            for message in errors:
                print(message)
        return 0
    except Exception as exc:
        print(f"登録失敗: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
