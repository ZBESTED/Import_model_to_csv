import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from PIL import Image, ImageTk
import pandas as pd
import os
import csv
import json
from datetime import datetime

class RecipeMapperApp:
    def __init__(self, root):
        self.root = root
        self.root.title("📋 Recipe CSV Exporter")
        self.root.geometry("1000x800")
        self.root.configure(bg="#f0f0f5")

        self.df = None
        self.field_mappings = {}
        self.template_fields = []
        self.template_image_path = None
        self.image_visible = True
        self.template_base_dir = os.path.join(os.getcwd(), "templates")

        self.build_gui()
        self.load_template_dropdown()

    def build_gui(self):
        font_bold = ("Segoe UI", 12, "bold")
        font_normal = ("Segoe UI", 12)

        # ===== Template Selection =====
        img_frame = tk.Frame(self.root, bg="#f0f0f5")
        img_frame.pack(pady=10)

        tk.Label(img_frame, text="เลือก Template:", font=font_normal, bg="#f0f0f5").grid(row=0, column=0, padx=10)

        self.template_cb = ttk.Combobox(img_frame, values=[], state="disabled", width=40, font=font_normal)
        self.template_cb.grid(row=0, column=1)
        self.template_cb.bind("<<ComboboxSelected>>", self.template_selected)

        tk.Button(img_frame, text="👁‍🔦 Toggle Template Preview", font=font_normal,
                  command=self.toggle_image).grid(row=0, column=2, padx=10)

        self.image_label = tk.Label(img_frame, bg="#f0f0f5")
        self.image_label.grid(row=1, column=0, columnspan=3, pady=10)

        # ===== File selection =====
        tk.Button(self.root, text="📂 เลือกไฟล์ Excel", font=font_bold,
                  command=self.load_excel, bg="#0066cc", fg="white", width=30).pack(pady=15)

        # ===== Mapping =====
        mapping_frame = tk.Frame(self.root, bg="#f0f0f5")
        mapping_frame.pack(pady=10)

        tk.Label(mapping_frame, text="Field จาก Template:", font=font_normal, bg="#f0f0f5").grid(row=0, column=0, padx=10)
        self.template_field_cb = ttk.Combobox(mapping_frame, state="disabled", width=30, font=font_normal)
        self.template_field_cb.grid(row=1, column=0, padx=10)

        tk.Label(mapping_frame, text="คอลัมน์ใน Excel:", font=font_normal, bg="#f0f0f5").grid(row=0, column=1, padx=10)
        self.excel_column_cb = ttk.Combobox(mapping_frame, state="disabled", width=35, font=font_normal)
        self.excel_column_cb.grid(row=1, column=1, padx=10)

        self.add_mapping_btn = tk.Button(mapping_frame, text="➕ เพิ่ม Mapping", font=font_normal,
                                         command=self.add_mapping, bg="#007bff", fg="white", width=15, state="disabled")
        self.add_mapping_btn.grid(row=1, column=2, padx=10)

        # ===== Mapping List =====
        list_frame = tk.Frame(self.root, bg="#f0f0f5")
        list_frame.pack(pady=15)

        self.mapping_list = tk.Listbox(list_frame, font=("Consolas", 11), width=85, height=10, bg="white")
        self.mapping_list.pack(side=tk.LEFT, padx=10)

        scrollbar = tk.Scrollbar(list_frame, orient=tk.VERTICAL, command=self.mapping_list.yview)
        scrollbar.pack(side=tk.LEFT, fill=tk.Y)
        self.mapping_list.config(yscrollcommand=scrollbar.set)

        tk.Button(list_frame, text="🗑 ลบ Mapping ที่เลือก", font=font_normal, command=self.remove_mapping,
                  bg="#dc3545", fg="white", width=25).pack(side=tk.LEFT, padx=10)

        # ===== Export Button =====
        tk.Button(self.root, text="📤 Export เป็น Recipe CSV", font=font_bold,
                  command=self.export_csvs, bg="#28a745", fg="white", width=35).pack(pady=25)

    def load_template_dropdown(self):
        try:
            template_dir = self.template_base_dir
            if not os.path.isdir(template_dir):
                raise FileNotFoundError("โฟลเดอร์ templates ไม่อยู่ในที่เดียวกับไฟล์ .py")
            files = os.listdir(template_dir)
            template_files = [f for f in files if f.endswith(".json")]
            self.template_cb["values"] = template_files
            self.template_cb["state"] = "readonly"
        except Exception as e:
            messagebox.showerror("เกิดข้อผิดพลาด", f"ไม่พบโฟลเดอร์ templates\n\n{str(e)}")

    def template_selected(self, event):
        name = self.template_cb.get()
        path = os.path.join(self.template_base_dir, name)

        try:
            with open(path, "r", encoding="utf-8") as f:
                template = json.load(f)
                self.template_fields = template["fields"]
                self.template_image_path = os.path.join(self.template_base_dir, os.path.basename(template["image"]))
                self.template_field_cb["values"] = self.template_fields
                self.template_field_cb["state"] = "readonly"
                self.add_mapping_btn["state"] = "disabled"
                self.show_image()
                messagebox.showinfo("โหลดสำเร็จ", f"Template '{name}' โหลดแล้ว ✅")
        except Exception as e:
            messagebox.showerror("โหลด Template ไม่สำเร็จ", str(e))

    def show_image(self):
        if self.template_image_path and self.image_visible:
            try:
                img = Image.open(self.template_image_path)
                img = img.resize((700, 200))
                self.img_preview = ImageTk.PhotoImage(img)
                self.image_label.config(image=self.img_preview)
                self.image_label.image = self.img_preview
            except Exception as e:
                messagebox.showerror("เกิดข้อผิดพลาด", str(e))
        else:
            self.image_label.config(image="", text="")

    def toggle_image(self):
        self.image_visible = not self.image_visible
        self.show_image()

    def load_excel(self):
        file_path = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx")])
        if not file_path:
            return
        try:
            self.df = pd.read_excel(file_path, header=1)
            columns = list(self.df.columns)
            self.excel_column_cb["values"] = columns
            self.excel_column_cb["state"] = "readonly"
            self.add_mapping_btn["state"] = "normal"
            messagebox.showinfo("โหลดสำเร็จ", "โหลดไฟล์ Excel แล้ว ✅")
        except Exception as e:
            messagebox.showerror("เกิดข้อผิดพลาด", str(e))

    def add_mapping(self):
        tf = self.template_field_cb.get()
        ec = self.excel_column_cb.get()
        if not tf or not ec:
            messagebox.showerror("ข้อผิดพลาด", "กรุณาเลือกทั้ง Template Field และ Excel Column")
            return
        self.field_mappings[tf] = ec
        self.update_mapping_list()

    def remove_mapping(self):
        selected = self.mapping_list.curselection()
        if not selected:
            messagebox.showwarning("ยังไม่ได้เลือก", "กรุณาเลือก Mapping ที่ต้องการลบ")
            return
        line = self.mapping_list.get(selected[0])
        field = line.split("←")[0].strip()
        if field in self.field_mappings:
            del self.field_mappings[field]
        self.update_mapping_list()

    def update_mapping_list(self):
        self.mapping_list.delete(0, tk.END)
        for tf, ec in self.field_mappings.items():
            self.mapping_list.insert(tk.END, f"{tf:<20} ← {ec}")

    def export_csvs(self):
        if self.df is None:
            messagebox.showerror("ยังไม่ได้เลือกไฟล์", "กรุณาเลือกไฟล์ Excel ก่อน")
            return
        if ":RECIPE_NAME" not in self.field_mappings:
            messagebox.showerror("จำเป็นต้องแมป", "กรุณาแมป ':RECIPE_NAME'")
            return

        output_folder = "recipes_output"
        os.makedirs(output_folder, exist_ok=True)

        for idx, row in self.df.iterrows():
            recipe_id = str(row.get(self.field_mappings.get(":RECIPE_ID"), idx + 1)).strip()
            model_code = str(row.get(self.field_mappings[":RECIPE_NAME"], "")).strip()
            device_num = int(row.get(self.field_mappings.get(":DEVICE_NUM"), 3))
            record_num = str(row.get(self.field_mappings.get(":RECORD_NUM"), 100)).strip()
            record_name = str(row.get(self.field_mappings.get(":RECORD_NAME"), model_code)).strip()
            update_time = str(row.get(self.field_mappings.get(":UPDATE"), datetime.now().strftime("%m/%d/%Y %H:%M"))).strip()

            if not model_code or model_code.lower() == "nan":
                continue

            lines = [
                [":GT2K_RECIPE", "0"],
                [":RECIPE_ID", recipe_id],
                [":RECIPE_NAME", model_code],
                [":DEVICE_NUM", str(device_num)],
                [":RECORD_NUM", record_num],
                [":DATE_ORDER", "YYYY/MM/DD hh:mm:ss"],
                [":LOCAL_TIME"],
                [":TIME_INF_ORDER"],
                ["", "DEV_COMMENT", "DEV_TYPE", "DISP_TYPE", "DEV_SIZE", "1"],
                [":RECORD_NAME", "", "", "", "", record_name],
                [":RECORD_ATTR"],
                [":UPDATE", "", "", "", "", update_time],
            ]

            for i in range(1, device_num + 1):
                item_row = [
                    str(i),
                    str(row.get(self.field_mappings.get(":DEV_COMMENT_ITEM", ""), f"ITEM {i}")).strip(),
                    str(row.get(self.field_mappings.get(":DEV_TYPE_ITEM", ""), "BIN16")).strip(),
                    str(row.get(self.field_mappings.get(":DISP_TYPE_ITEM", ""), "DEC")).strip(),
                    str(row.get(self.field_mappings.get(":DEV_SIZE_ITEM", ""), "1")).strip(),
                    "0"
                ]
                lines.append(item_row)

            safe_name = model_code.replace("/", "_").replace("\\", "_")
            file_path = os.path.join(output_folder, f"{safe_name}.csv")
            with open(file_path, mode="w", newline="") as f:
                writer = csv.writer(f)
                writer.writerows(lines)

        messagebox.showinfo("สำเร็จ", f"สร้างไฟล์แล้วในโฟลเดอร์ '{output_folder}'")

if __name__ == "__main__":
    root = tk.Tk()
    app = RecipeMapperApp(root)
    root.mainloop()
