import tkinter as tk
from tkinter import filedialog, scrolledtext, messagebox
import os
from copy import deepcopy
import pandas as pd
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
import barcode
from barcode.writer import ImageWriter

# ====== 样式 & 条码 ======
barcode_width_inch = 2.2
line_spacing_pt = 0.0
last_line_font_pt = 8
space_between_last_line = "     "
writer_options_template = {
    'module_width': 0.6,
    'module_height': 5,
    'font_size': 8,
    'text_distance': 4.0,
    'quiet_zone': 0.01
}


def log_message(log_widget, message, color="black"):
    log_widget.config(state="normal")
    log_widget.insert(tk.END, message + "\n", color)
    log_widget.see(tk.END)
    log_widget.config(state="disabled")


def parse_date_flexible(x):
    if pd.isna(x):
        return None
    try:
        return pd.to_datetime(x).date()
    except:
        s = str(x).replace('.', '-').replace('/', '-').replace('年', '-').replace('月', '-').replace('日', '')
        try:
            return pd.to_datetime(s).date()
        except:
            return None


def generate_barcode_image(value, label):
    if not value or str(value).strip().lower() in ['nan', 'none']:
        return None, f"{label}: (无数据)"
    safe_val = "".join(c for c in str(value) if c.isalnum() or c in ('-', '_'))
    barcode_dir = "barcodes"
    os.makedirs(barcode_dir, exist_ok=True)
    path = os.path.join(barcode_dir, f"{label}_{safe_val}.png")

    writer_options = deepcopy(writer_options_template)
    possible_fonts = [
        r"C:\Windows\Fonts\arial.ttf",
        r"C:\Windows\Fonts\tahoma.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
    ]
    for f in possible_fonts:
        if os.path.exists(f):
            writer_options['font_path'] = f
            break
    else:
        writer_options['write_text'] = False

    try:
        EAN = barcode.get_barcode_class('code128')
        ean = EAN(str(value), writer=ImageWriter())
        ean.save(path.replace('.png', ''), options=writer_options)
        return path, None
    except Exception as e:
        return None, f"{label}: (条码生成失败: {e})"


def clear_cell(cell):
    # Remove all paragraphs from a cell (safely)
    for p in list(cell.paragraphs):
        try:
            p._element.getparent().remove(p._element)
        except Exception:
            pass


def insert_centered_paragraph(cell, text, bold=False, font_pt=8, space_after=line_spacing_pt):
    p = cell.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(str(text) if text else '')
    run.bold = bold
    run.font.size = Pt(font_pt)
    p.paragraph_format.space_after = Pt(space_after)
    return p


def insert_label_and_barcode(cell, label, value):
    """
    在同一行插入文字和条码图片，去掉底部多余空白
    """
    img_path, err = generate_barcode_image(value, label)
    p = cell.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(0)  # 去掉底部空白
    run_label = p.add_run(f"{label}: ")
    run_label.font.size = Pt(8)

    if err:
        # 如果条码生成失败，则显示错误文字
        run_err = p.add_run(err)
        run_err.font.size = Pt(8)
        return

    # 插入条码图片，紧跟文字
    try:
        run_img = p.add_run()
        run_img.add_picture(img_path, width=Inches(barcode_width_inch))
    except Exception as e:
        p.add_run(f"(图片插入失败: {e})")




def clear_middle_column(table, middle_idx=1):
    for row in table.rows:
        clear_cell(row.cells[middle_idx])


def append_table_copy(document, table):
    tbl_xml = deepcopy(table._tbl)
    document._body._element.append(tbl_xml)
    return document.tables[-1]


# ============= 生成逻辑（使用预加载 matched_df） =============
def generate_labels_with_quantity_from_matched(matched_df, db_map, template_path, output_path, qty_map, log_widget):
    """
    matched_df: dataframe 已经按 load_preview 加载并筛选好的行，index 0..N-1
    db_map: 从数据库表构建的映射
    qty_map: dict {index_in_matched: qty}
    """
    try:
        if matched_df is None or matched_df.empty:
            log_message(log_widget, "⚠️ 没有匹配数据可生成。", "red")
            return

        # build flattened list of rows according to qty_map
        total_labels = []
        for i in matched_df.index:
            qty = int(qty_map.get(i, 0) or 0)
            for _ in range(max(0, qty)):
                total_labels.append(matched_df.loc[i])

        if len(total_labels) == 0:
            log_message(log_widget, "⚠️ 没有需要生成的标签（所有数量为0）。", "red")
            return

        doc = Document(template_path)
        first_table = doc.tables[0]
        # Ensure middle column blank initially
        clear_middle_column(first_table, middle_idx=1)

        label_positions = [(0, 0), (0, 2), (1, 0), (1, 2), (2, 0), (2, 2)]
        per_page = len(label_positions)

        log_message(log_widget, f"📄 将生成 {len(total_labels)} 个标签（按行数量合计）...", "black")

        idx = 0
        first_page = True

        while idx < len(total_labels):
            # Decide which table to use
            if first_page:
                page_table = first_table
                first_page = False
            else:
                page_table = append_table_copy(doc, first_table)
                # clear the new page's middle column too
                clear_middle_column(page_table, middle_idx=1)

            # Before filling, clear all cells on this page so leftover template text won't remain
            for r in page_table.rows:
                for c in r.cells:
                    clear_cell(c)
                    c.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

            # Fill up to per_page labels for this page
            for pos in label_positions:
                if idx >= len(total_labels):
                    break
                row = total_labels[idx]
                row_idx, col_idx = pos
                cell = page_table.rows[row_idx].cells[col_idx]

                # Clear cell in case (redundant but safe)
                clear_cell(cell)
                cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

                # Fill content (same fields as original)
                insert_centered_paragraph(cell, f"DateReceived: {row.iloc[0]}")
                insert_centered_paragraph(cell, f"PO#: {row.iloc[9] if len(row) > 9 else ''}")
                insert_centered_paragraph(cell, str(row.iloc[3] if len(row) > 3 else ''))
                insert_centered_paragraph(cell, str(row.iloc[5] if len(row) > 5 else ''))

                g_val = str(row.iloc[6]) if len(row) > 6 and not pd.isna(row.iloc[6]) else ''
                h_val = str(row.iloc[7]) if len(row) > 7 and not pd.isna(row.iloc[7]) else ''
                insert_label_and_barcode(cell, "Qty", f"{g_val}{h_val}")

                sap_val = row.iloc[4] if len(row) > 4 else ''
                insert_label_and_barcode(cell, "SAP", sap_val)
                lot_val = row.iloc[14] if len(row) > 14 else ''
                insert_label_and_barcode(cell, "Lot", lot_val)
                rea_val = row.iloc[15] if len(row) > 15 else ''
                insert_label_and_barcode(cell, "Rea", rea_val)

                sap_key = str(sap_val).strip().lower() if sap_val and str(sap_val).strip().lower() != 'nan' else ''
                if sap_key in db_map:
                    prod_a, prod_d = db_map[sap_key]
                    insert_centered_paragraph(cell, f"{prod_a}{space_between_last_line}{prod_d}", bold=True, font_pt=last_line_font_pt)
                else:
                    insert_centered_paragraph(cell, f"(未找到){space_between_last_line}(未找到)", bold=True, font_pt=last_line_font_pt)

                idx += 1

        # Save
        doc.save(output_path)
        log_message(log_widget, f"✅ 已生成文件：{output_path} （共 {len(total_labels)} 个标签）", "green")

    except Exception as e:
        log_message(log_widget, f"❌ 出错：{e}", "red")


# ============= GUI =============
def run_gui():
    root = tk.Tk()
    root.title("Word 标签生成器（带逐行数量选择）")
    # 更宽更高，避免控件被遮挡
    root.geometry("1100x800")

    # --- 顶部路径输入 ---
    frame_top = tk.Frame(root)
    frame_top.pack(fill="x", padx=8, pady=6)

    tk.Label(frame_top, text="主表 Excel：").grid(row=0, column=0, sticky="w")
    entry_excel = tk.Entry(frame_top, width=90)
    entry_excel.grid(row=0, column=1, sticky="w", padx=4)
    tk.Button(frame_top, text="选择文件", command=lambda: entry_excel.delete(0, tk.END) or entry_excel.insert(0, filedialog.askopenfilename())).grid(row=0, column=2, padx=4)

    tk.Label(frame_top, text="数据库 Excel：").grid(row=1, column=0, sticky="w")
    entry_db = tk.Entry(frame_top, width=90)
    entry_db.grid(row=1, column=1, sticky="w", padx=4)
    tk.Button(frame_top, text="选择文件", command=lambda: entry_db.delete(0, tk.END) or entry_db.insert(0, filedialog.askopenfilename())).grid(row=1, column=2, padx=4)

    tk.Label(frame_top, text="模板 Word：").grid(row=2, column=0, sticky="w")
    entry_tpl = tk.Entry(frame_top, width=90)
    entry_tpl.grid(row=2, column=1, sticky="w", padx=4)
    tk.Button(frame_top, text="选择文件", command=lambda: entry_tpl.delete(0, tk.END) or entry_tpl.insert(0, filedialog.askopenfilename())).grid(row=2, column=2, padx=4)

    tk.Label(frame_top, text="Receiving Date (例: 2025.09.27)：").grid(row=3, column=0, sticky="w")
    entry_date = tk.Entry(frame_top, width=20)
    entry_date.grid(row=3, column=1, sticky="w", padx=4)

    tk.Label(frame_top, text="输出文件路径：").grid(row=4, column=0, sticky="w")
    entry_output = tk.Entry(frame_top, width=90)
    entry_output.insert(0, "output_final.docx")
    entry_output.grid(row=4, column=1, sticky="w", padx=4)
    tk.Button(frame_top, text="选择保存位置", command=lambda: entry_output.delete(0, tk.END) or entry_output.insert(0, filedialog.asksaveasfilename(defaultextension=".docx"))).grid(row=4, column=2, padx=4)

    # --- 中间预览（带滚动） ---
    frame_mid = tk.Frame(root)
    frame_mid.pack(fill="both", expand=True, padx=8, pady=6)

    lbl = tk.Label(frame_mid, text="匹配记录（每行后输入数量，0=不生成）", font=("Arial", 11, "bold"))
    lbl.pack(anchor="w")

    canvas = tk.Canvas(frame_mid)
    v_scroll = tk.Scrollbar(frame_mid, orient="vertical", command=canvas.yview)
    h_scroll = tk.Scrollbar(frame_mid, orient="horizontal", command=canvas.xview)
    scrollable_frame = tk.Frame(canvas)

    scrollable_frame.bind(
        "<Configure>",
        lambda e: canvas.configure(
            scrollregion=canvas.bbox("all")
        )
    )

    canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
    canvas.configure(yscrollcommand=v_scroll.set, xscrollcommand=h_scroll.set)

    canvas.pack(side="left", fill="both", expand=True)
    v_scroll.pack(side="right", fill="y")
    h_scroll.pack(side="bottom", fill="x")

    # 日志框
    log_box = scrolledtext.ScrolledText(root, width=130, height=8, state="disabled")
    log_box.pack(fill="x", padx=8, pady=6)
    log_box.tag_config("red", foreground="red")
    log_box.tag_config("green", foreground="green")

    # 按钮区
    frame_btn = tk.Frame(root)
    frame_btn.pack(fill="x", padx=8, pady=6)
    btn_load = tk.Button(frame_btn, text="加载并预览匹配记录", bg="#2196F3", fg="white", width=25)
    btn_load.pack(side="left", padx=6)
    btn_generate = tk.Button(frame_btn, text="生成 Word 文件", bg="#4CAF50", fg="white", width=25)
    btn_generate.pack(side="left", padx=6)

    # 存储 matched_df, db_map, qty widgets
    matched_df = None
    db_map = {}
    qty_widgets = {}  # index -> tk.Variable

    def load_and_show():
        nonlocal matched_df, db_map, qty_widgets
        # 清空 previous
        for w in scrollable_frame.winfo_children():
            w.destroy()
        qty_widgets.clear()
        matched_df = None
        db_map = {}

        excel_path = entry_excel.get()
        db_path = entry_db.get()
        date_str = entry_date.get()

        if not excel_path or not os.path.exists(excel_path):
            messagebox.showerror("错误", "请先选择主表 Excel 文件。")
            return
        if not db_path or not os.path.exists(db_path):
            messagebox.showerror("错误", "请先选择数据库 Excel 文件。")
            return
        if not date_str:
            messagebox.showerror("错误", "请先填写日期。")
            return

        try:
            df_main = pd.read_excel(excel_path, sheet_name="3200 MIGO", dtype=object)
            df_main['ReceivingDate_norm'] = df_main.iloc[:, 0].apply(parse_date_flexible)
            df_db = pd.read_excel(db_path, sheet_name="product-db", dtype=object)
        except Exception as e:
            messagebox.showerror("错误", f"读取 Excel 失败: {e}")
            return

        # build db_map
        for _, r in df_db.iterrows():
            key = str(r.iloc[4]).strip().lower() if not pd.isna(r.iloc[4]) else ''
            if key:
                db_map[key] = (str(r.iloc[0]) if not pd.isna(r.iloc[0]) else '', str(r.iloc[3]) if not pd.isna(r.iloc[3]) else '')

        target = parse_date_flexible(date_str)
        if target is None:
            messagebox.showerror("错误", "无法识别输入日期，请使用类似 2025.09.27 的格式。")
            return

        matched_df = df_main[df_main['ReceivingDate_norm'] == target].reset_index(drop=True)
        if matched_df.empty:
            log_message(log_box, "⚠️ 未找到匹配数据。", "red")
            return

        # Display each row in one line, with spinbox to choose qty
        for i, row in matched_df.iterrows():
            # Build readable one-line text (select key columns safely)
            po = row.iloc[9] if len(row) > 9 and not pd.isna(row.iloc[9]) else ''
            sap = row.iloc[4] if len(row) > 4 and not pd.isna(row.iloc[4]) else ''
            qty_field = ''
            if len(row) > 6 and not pd.isna(row.iloc[6]):
                qty_field += str(row.iloc[6])
            if len(row) > 7 and not pd.isna(row.iloc[7]):
                qty_field += str(row.iloc[7])
            lot = row.iloc[14] if len(row) > 14 and not pd.isna(row.iloc[14]) else ''
            rea = row.iloc[15] if len(row) > 15 and not pd.isna(row.iloc[15]) else ''

            text = f"{i+1}. PO#: {po} | SAP: {sap} | QtyField: {qty_field} | Lot: {lot} | Rea: {rea}"

            row_fr = tk.Frame(scrollable_frame)
            row_fr.pack(fill="x", anchor="w", pady=2)

            # large label that can wrap horizontally if window small; set anchor left
            lbl = tk.Label(row_fr, text=text, anchor="w", justify="left")
            lbl.pack(side="left", fill="x", expand=True, padx=(4, 8))

            qty_var = tk.IntVar(value=1)  # default 1
            spin = tk.Spinbox(row_fr, from_=0, to=100, width=6, textvariable=qty_var)
            spin.pack(side="right", padx=6)
            qty_widgets[i] = qty_var

        log_message(log_box, f"✅ 加载完成：共 {len(matched_df)} 条记录。请在右侧输入每条要生成的数量（0=不生成）。", "green")

    def on_generate_click():
        nonlocal matched_df, db_map, qty_widgets
        if matched_df is None or matched_df.empty:
            messagebox.showerror("错误", "请先加载匹配记录。")
            return
        tpl = entry_tpl.get()
        outp = entry_output.get()
        if not tpl or not os.path.exists(tpl):
            messagebox.showerror("错误", "请先选择有效的模板 Word 文件。")
            return
        if not outp:
            messagebox.showerror("错误", "请先选择输出文件路径。")
            return

        # build qty_map
        qty_map = {}
        for i, var in qty_widgets.items():
            try:
                qty_map[i] = int(var.get())
            except:
                qty_map[i] = 0

        # call generation using matched_df and db_map
        generate_labels_with_quantity_from_matched(matched_df, db_map, tpl, outp, qty_map, log_box)

    btn_load.config(command=load_and_show)
    btn_generate.config(command=on_generate_click)

    root.mainloop()


if __name__ == "__main__":
    run_gui()
