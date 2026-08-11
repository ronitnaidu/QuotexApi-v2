#!/usr/bin/env python3
"""Open a candle Excel export and view candle rows + a mini chart."""
from __future__ import annotations

import os
from datetime import datetime
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from openpyxl import load_workbook


DEFAULT_FILE = "candles_export.xlsx"
DEFAULT_DISPLAY_ROWS = 20
DEFAULT_CHART_CANDLES = 50


class CandleViewer:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Candle Viewer")
        self.root.geometry("1100x720")
        self.filepath = DEFAULT_FILE
        self.candles: list[dict[str, float | int | str]] = []

        self._build_ui()
        self.load_file(self.filepath)

    def _build_ui(self) -> None:
        toolbar = ttk.Frame(self.root, padding=(8, 8, 8, 0))
        toolbar.pack(fill="x")

        ttk.Label(toolbar, text="File:").pack(side="left")
        self.file_label = ttk.Label(toolbar, text=self.filepath, width=60)
        self.file_label.pack(side="left", padx=(4, 8))

        ttk.Button(toolbar, text="Open Excel...", command=self.choose_file).pack(side="left")
        ttk.Button(toolbar, text="Refresh", command=self.refresh).pack(side="left", padx=(8, 0))

        ttk.Label(toolbar, text="Show rows:").pack(side="left", padx=(18, 0))
        self.show_rows = tk.IntVar(value=DEFAULT_DISPLAY_ROWS)
        rows_spin = ttk.Spinbox(toolbar, from_=5, to=200, textvariable=self.show_rows, width=5)
        rows_spin.pack(side="left", padx=(4, 0))
        ttk.Button(toolbar, text="Reload", command=self.refresh).pack(side="left", padx=(8, 0))

        self.status_label = ttk.Label(self.root, text="Ready", anchor="w")
        self.status_label.pack(fill="x", padx=8, pady=(4, 0))

        content = ttk.Frame(self.root, padding=8)
        content.pack(fill="both", expand=True)

        left_frame = ttk.Frame(content)
        left_frame.pack(side="left", fill="both", expand=True)

        chart_frame = ttk.LabelFrame(left_frame, text="Candlestick chart")
        chart_frame.pack(fill="both", expand=False, pady=(0, 8))
        self.canvas = tk.Canvas(chart_frame, width=1040, height=320, background="#ffffff")
        self.canvas.pack(fill="both", expand=True)

        table_frame = ttk.LabelFrame(left_frame, text="Latest candles")
        table_frame.pack(fill="both", expand=True)

        self.tree = ttk.Treeview(table_frame, show="headings", selectmode="browse")
        self.tree.pack(fill="both", expand=True, side="left")
        scrollbar = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        scrollbar.pack(side="right", fill="y")
        self.tree.configure(yscrollcommand=scrollbar.set)

        self.root.bind("<Return>", lambda event: self.refresh())

    def choose_file(self) -> None:
        path = filedialog.askopenfilename(
            title="Open candle export",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*")],
            initialfile=self.filepath,
        )
        if path:
            self.filepath = path
            self.file_label.config(text=self.filepath)
            self.load_file(self.filepath)

    def refresh(self) -> None:
        self.load_file(self.filepath)

    def _parse_time_value(self, time_val: object) -> int | datetime | None:
        if isinstance(time_val, datetime):
            return time_val
        if isinstance(time_val, (int, float)):
            try:
                return int(time_val)
            except (TypeError, ValueError):
                return None
        if isinstance(time_val, str):
            text = time_val.strip()
            if not text:
                return None
            if text.isdigit():
                try:
                    return int(text)
                except ValueError:
                    pass
            for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%dT%H:%M:%S"):
                try:
                    return datetime.strptime(text, fmt)
                except ValueError:
                    continue
            try:
                return datetime.fromisoformat(text)
            except ValueError:
                return None
        return None

    def _format_time_value(self, time_val: object) -> str:
        if isinstance(time_val, datetime):
            return time_val.strftime("%Y-%m-%d %H:%M:%S")
        if isinstance(time_val, (int, float)):
            try:
                return datetime.fromtimestamp(int(time_val)).strftime("%Y-%m-%d %H:%M:%S")
            except (TypeError, ValueError, OSError):
                return str(time_val)
        if isinstance(time_val, str):
            try:
                dt = datetime.fromisoformat(time_val.strip())
                return dt.strftime("%Y-%m-%d %H:%M:%S")
            except ValueError:
                return time_val
        return "" if time_val is None else str(time_val)

    def load_file(self, path: str) -> None:
        if not os.path.exists(path):
            self._set_status(f"File not found: {path}")
            messagebox.showwarning("File not found", f"Cannot open {path}")
            return

        try:
            workbook = load_workbook(path, data_only=True)
            sheet = workbook.active
            rows = list(sheet.iter_rows(values_only=True))
        except Exception as exc:
            self._set_status(f"Error reading file: {exc}")
            messagebox.showerror("Read error", str(exc))
            return

        if not rows or not rows[0]:
            self._set_status("Excel file contains no data")
            messagebox.showwarning("No data", "Excel file does not contain valid candle rows.")
            return

        header = [str(column).strip() for column in rows[0]]
        normalized = {name.lower(): idx for idx, name in enumerate(header)}
        if "time" not in normalized:
            self._set_status("Missing 'time' column")
            messagebox.showwarning("Invalid file", "Excel file must contain a 'time' column.")
            return

        self.candles = []
        for row in rows[1:]:
            if not row or len(row) < len(header):
                continue
            candle = {header[i]: row[i] for i in range(len(header))}
            time_val = row[normalized["time"]]
            parsed_time = self._parse_time_value(time_val)
            if parsed_time is None:
                continue
            candle["time"] = parsed_time
            self.candles.append(candle)

        if not self.candles:
            self._set_status("No valid candles found")
            messagebox.showwarning("No data", "No valid candle rows were found in the Excel file.")
            return

        self._set_status(f"Loaded {len(self.candles)} candles from {os.path.basename(path)}")
        self._update_table()
        self._draw_chart()

    def _update_table(self) -> None:
        self.tree.delete(*self.tree.get_children())
        if not self.candles:
            return

        header = list(self.candles[0].keys())
        self.tree["columns"] = header
        for col in header:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=110, anchor="center")

        display_count = max(1, self.show_rows.get())
        for candle in self.candles[-display_count:]:
            row = []
            for key in header:
                value = candle.get(key, "")
                if key.lower() == "time":
                    value = self._format_time_value(value)
                row.append(value)
            self.tree.insert("", "end", values=row)

    def _draw_chart(self) -> None:
        self.canvas.delete("all")
        if not self.candles:
            return

        chart_candles = self.candles[-DEFAULT_CHART_CANDLES :]
        prices = [float(c.get("high", 0) or 0) for c in chart_candles]
        prices += [float(c.get("low", 0) or 0) for c in chart_candles]
        if not prices:
            return

        width = int(self.canvas.winfo_width()) or 1040
        height = int(self.canvas.winfo_height()) or 320
        margin_x = 40
        margin_y = 20

        x_count = len(chart_candles)
        if x_count < 2:
            return

        high_price = max(prices)
        low_price = min(prices)
        price_range = max(high_price - low_price, 0.001)

        def y_for_price(price: float) -> float:
            return margin_y + (high_price - price) / price_range * (height - margin_y * 2)

        candle_width = max(4, (width - margin_x * 2) / x_count * 0.5)
        step = (width - margin_x * 2) / x_count

        self.canvas.create_rectangle(
            margin_x, margin_y, width - margin_x, height - margin_y,
            outline="#cccccc"
        )
        self.canvas.create_text(margin_x + 4, margin_y + 4, anchor="nw",
                                text=f"{self._format_time_value(chart_candles[0]['time'])[:-3]}"
                                     f" → {self._format_time_value(chart_candles[-1]['time'])[:-3]}"
                                     f"  /  {len(chart_candles)} candles", fill="#333333")

        for index, candle in enumerate(chart_candles):
            x = margin_x + (index + 0.5) * step
            high = float(candle.get("high", 0) or 0)
            low = float(candle.get("low", 0) or 0)
            open_ = float(candle.get("open", 0) or 0)
            close = float(candle.get("close", 0) or 0)
            y_high = y_for_price(high)
            y_low = y_for_price(low)
            y_open = y_for_price(open_)
            y_close = y_for_price(close)
            color = "#0f9d58" if close >= open_ else "#db4437"

            self.canvas.create_line(x, y_high, x, y_low, fill=color, width=1)
            self.canvas.create_rectangle(
                x - candle_width / 2,
                y_open,
                x + candle_width / 2,
                y_close,
                fill=color,
                outline=color,
            )

        for tick in range(5):
            price = low_price + (high_price - low_price) * tick / 4
            y = y_for_price(price)
            self.canvas.create_line(margin_x, y, width - margin_x, y, fill="#e8e8e8", dash=(2, 4))
            self.canvas.create_text(margin_x - 4, y, anchor="e", text=f"{price:.5f}", fill="#333333")

    def _set_status(self, message: str) -> None:
        self.status_label.config(text=message)


def main() -> None:
    root = tk.Tk()
    viewer = CandleViewer(root)
    root.mainloop()


if __name__ == "__main__":
    main()
