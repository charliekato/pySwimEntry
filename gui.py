#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Swim Entry GUI
大会番号とExcel格納Directoryを指定し、登録・削除のbackendを別プロセスで実行する。
"""
from __future__ import annotations

import subprocess
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

BASE_DIR = Path(__file__).resolve().parent
BACKEND = BASE_DIR / "swim_entry.py"
DELETE_BACKEND = BASE_DIR / "delete_data.py"


class SwimEntryApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Swim Entry")
        self.root.resizable(False, False)

        self.tournament_no = tk.StringVar()
        self.directory = tk.StringVar()
        self.status = tk.StringVar(value="大会番号とExcel格納Directoryを指定してください。")

        frame = ttk.Frame(root, padding=15)
        frame.grid(row=0, column=0, sticky="nsew")

        ttk.Label(frame, text="大会番号").grid(row=0, column=0, sticky="w", pady=5)
        self.no_entry = ttk.Entry(frame, textvariable=self.tournament_no, width=15)
        self.no_entry.grid(row=0, column=1, sticky="w", pady=5)

        ttk.Label(frame, text="Excel格納Directory").grid(row=1, column=0, sticky="w", pady=5)
        ttk.Entry(frame, textvariable=self.directory, width=48).grid(
            row=1, column=1, sticky="w", pady=5
        )
        ttk.Button(frame, text="参照...", command=self.choose_directory).grid(
            row=1, column=2, padx=(8, 0), pady=5
        )

        button_frame = ttk.Frame(frame)
        button_frame.grid(row=2, column=1, sticky="e", pady=(12, 5))
        self.run_button = ttk.Button(
            button_frame, text="登録実行", command=self.start_import
        )
        self.run_button.grid(row=0, column=0, padx=(0, 8))
        self.delete_button = ttk.Button(
            button_frame, text="登録データ削除", command=self.start_delete
        )
        self.delete_button.grid(row=0, column=1)

        ttk.Label(frame, textvariable=self.status, wraplength=480).grid(
            row=3, column=0, columnspan=3, sticky="w", pady=(8, 0)
        )

    def choose_directory(self):
        selected = filedialog.askdirectory(title="ExcelエントリーシートのDirectoryを選択")
        if selected:
            self.directory.set(selected)

    def get_tournament_no(self):
        try:
            tournament_no = int(self.tournament_no.get().strip())
        except ValueError:
            messagebox.showerror("入力エラー", "大会番号を整数で入力してください。")
            return None

        if not 1 <= tournament_no <= 32767:
            messagebox.showerror("入力エラー", "大会番号は1～32767の範囲で入力してください。")
            return None
        return tournament_no

    def start_import(self):
        tournament_no = self.get_tournament_no()
        if tournament_no is None:
            return

        directory = self.directory.get().strip()
        if not directory or not Path(directory).is_dir():
            messagebox.showerror("入力エラー", "有効なDirectoryを選択してください。")
            return

        if not BACKEND.is_file():
            messagebox.showerror("エラー", f"Backendが見つかりません。\n{BACKEND}")
            return

        if not messagebox.askyesno(
            "登録確認",
            f"大会番号: {tournament_no}\nDirectory: {directory}\n\n"
            "この内容でSQL Serverに登録します。よろしいですか？"
        ):
            return

        self.set_running("登録処理を実行しています...")
        threading.Thread(
            target=self.run_import_backend,
            args=(tournament_no, directory),
            daemon=True,
        ).start()

    def start_delete(self):
        tournament_no = self.get_tournament_no()
        if tournament_no is None:
            return

        if not DELETE_BACKEND.is_file():
            messagebox.showerror("エラー", f"削除プログラムが見つかりません。\n{DELETE_BACKEND}")
            return

        if not messagebox.askyesno(
            "登録データ削除の確認",
            f"大会番号: {tournament_no}\n\n"
            "この大会の選手・エントリー・所属・リレーチーム・記録・ラップを"
            "すべて削除します。\n\n"
            "削除したデータは元に戻せません。\n本当に削除してよろしいですか？",
            icon="warning",
        ):
            return

        self.set_running("登録データを削除しています...")
        threading.Thread(
            target=self.run_delete_backend,
            args=(tournament_no,),
            daemon=True,
        ).start()

    def set_running(self, message: str):
        self.run_button.configure(state="disabled")
        self.delete_button.configure(state="disabled")
        self.status.set(message)

    def run_import_backend(self, tournament_no: int, directory: str):
        command = [
            sys.executable, str(BACKEND),
            "--tournament-no", str(tournament_no),
            "--directory", directory,
        ]
        self.run_backend(command, "登録")

    def run_delete_backend(self, tournament_no: int):
        command = [sys.executable, str(DELETE_BACKEND), str(tournament_no)]
        self.run_backend(command, "削除")

    def run_backend(self, command: list[str], action: str):
        try:
            result = subprocess.run(
                command,
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                cwd=str(BASE_DIR),
            )
            output = result.stdout
            if result.stderr:
                output += "\n" + result.stderr
            self.root.after(0, self.show_result, result.returncode, output, action)
        except Exception as exc:
            self.root.after(0, self.show_result, 1, str(exc), action)

    def show_result(self, returncode: int, output: str, action: str):
        self.run_button.configure(state="normal")
        self.delete_button.configure(state="normal")
        self.status.set(f"{action}処理が終了しました。")
        if returncode == 0:
            messagebox.showinfo(
                f"Swim Entry - {action}完了",
                output or f"{action}が完了しました。",
            )
        else:
            messagebox.showerror(
                f"Swim Entry - {action}エラー",
                output or f"{action}に失敗しました。",
            )


def main():
    root = tk.Tk()
    SwimEntryApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
