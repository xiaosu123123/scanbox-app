import customtkinter as ctk
import tkinter as tk
from tkinter import simpledialog, messagebox
import winsound
import json
import os
import time
from datetime import datetime
import csv
import openpyxl

# ===================== 基础设置 =====================
ctk.set_appearance_mode("light")
ctk.set_default_color_theme("blue")

DATA_FILE = "data.json"
LOG_FILE = "scan_log.csv"


def beep_success():
    winsound.MessageBeep(winsound.MB_OK)


def beep_error():
    winsound.MessageBeep(winsound.MB_ICONHAND)


# ===================== 主程序 =====================
class App(ctk.CTk):

    def __init__(self):
        super().__init__()

        self.title("扫码装箱系统 V3.0（正式版）")
        self.geometry("1100x650")

        self.boxes = {}
        self.current_box = None
        self.box_index = 1

        self.load_data()
        self.create_ui()

        if not self.boxes:
            self.add_box("默认箱")

        self.refresh_all()

    # ================= 数据 =================
    def save_data(self):
        with open(DATA_FILE, "w", encoding="utf-8") as f:
            json.dump(self.boxes, f, ensure_ascii=False, indent=2)

    def load_data(self):
        if os.path.exists(DATA_FILE):
            with open(DATA_FILE, "r", encoding="utf-8") as f:
                self.boxes = json.load(f)

    def log(self, box_id, sku, qty):
        is_new = not os.path.exists(LOG_FILE)

        with open(LOG_FILE, "a", newline="", encoding="utf-8") as f:
            writer = csv.writer(f)

            if is_new:
                writer.writerow(["时间", "箱号", "SKU", "数量变化"])

            writer.writerow([
                datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                box_id,
                sku,
                qty
            ])

    # ================= UI =================
    def create_ui(self):

        self.left = ctk.CTkFrame(self, width=220)
        self.left.pack(side="left", fill="y", padx=10, pady=10)

        self.box_list = tk.Listbox(self.left, height=25)
        self.box_list.pack(fill="both", expand=True)
        self.box_list.bind("<<ListboxSelect>>", self.select_box)

        self.right = ctk.CTkFrame(self)
        self.right.pack(side="left", fill="both", expand=True, padx=10, pady=10)

        self.title_label = ctk.CTkLabel(
            self.right,
            text="扫码装箱系统 V3.0",
            font=("Microsoft YaHei", 24, "bold")
        )
        self.title_label.pack(pady=10)

        self.current_label = ctk.CTkLabel(self.right, text="")
        self.current_label.pack(pady=5)

        self.textbox = ctk.CTkTextbox(self.right, width=500, height=300)
        self.textbox.pack(pady=10)

        self.entry = ctk.CTkEntry(self.right, placeholder_text="扫码SKU...")
        self.entry.pack(pady=10)
        self.entry.bind("<Return>", self.scan)

        btns = ctk.CTkFrame(self.right)
        btns.pack(pady=10)

        ctk.CTkButton(btns, text="新建箱", command=self.new_box).grid(row=0, column=0, padx=10)
        ctk.CTkButton(btns, text="封箱", command=self.close_box).grid(row=0, column=1, padx=10)
        ctk.CTkButton(btns, text="导出Excel", command=self.export_excel).grid(row=0, column=2, padx=10)

    # ================= BOX =================
    def add_box(self, name):
        box_id = f"BOX{self.box_index:03d}"
        self.box_index += 1

        self.boxes[box_id] = {
            "name": name,
            "status": "OPEN",
            "items": {}
        }

        self.current_box = box_id
        self.save_data()
        self.refresh_all()

    def new_box(self):
        name = simpledialog.askstring("新建箱", "请输入箱名：")
        if name:
            self.add_box(name)

    def close_box(self):
        if not self.current_box:
            return

        self.boxes[self.current_box]["status"] = "CLOSED"
        self.save_data()
        beep_success()
        self.refresh_all()

    def select_box(self, event):
        if not self.box_list.curselection():
            return

        index = self.box_list.curselection()[0]
        self.current_box = list(self.boxes.keys())[index]
        self.refresh_all()

    # ================= SCAN =================
    def scan(self, event=None):
        sku = self.entry.get().strip()
        self.entry.delete(0, "end")

        if not self.current_box:
            beep_error()
            return

        box = self.boxes[self.current_box]

        if box["status"] == "CLOSED":
            beep_error()
            return

        box["items"][sku] = box["items"].get(sku, 0) + 1

        self.log(self.current_box, sku, 1)
        self.save_data()

        beep_success()
        self.refresh_all()

    # ================= 导出 =================
    def export_excel(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "装箱数据"

        ws.append(["箱号", "箱名", "状态", "SKU", "数量"])

        for box_id, box in self.boxes.items():
            for sku, qty in box["items"].items():
                ws.append([box_id, box["name"], box["status"], sku, qty])

        file = "export.xlsx"
        wb.save(file)

        messagebox.showinfo("导出成功", f"已生成 {file}")

    # ================= UI刷新 =================
    def refresh_all(self):
        self.box_list.delete(0, "end")

        for box_id, box in self.boxes.items():
            mark = "✔" if box["status"] == "CLOSED" else "●"
            self.box_list.insert("end", f"{mark} {box_id} - {box['name']}")

        if self.current_box:
            box = self.boxes[self.current_box]
            self.current_label.configure(
                text=f"当前箱：{self.current_box} ({box['status']})"
            )

            self.textbox.delete("0.0", "end")
            self.textbox.insert("end", "SKU\t数量\n-------------------\n")

            for sku, qty in box["items"].items():
                self.textbox.insert("end", f"{sku}\t{qty}\n")


# ===================== RUN =====================
if __name__ == "__main__":
    app = App()
    app.mainloop()