import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH

# ================== CHỨC NĂNG ==================

def them_du_lieu():
    try:
        # ===== THÔNG SỐ CỐ ĐỊNH =====
        MNDBT = float(entry_mndbt.get())
        MNDGC = float(entry_mndgc.get())
        dead = float(entry_dead.get())
        spillway = float(entry_spillway.get())

        # ===== MỰC NƯỚC CAO NHẤT (6 DÒNG) =====
        max_list = []
        for d, l in max_entries:
            if d.get().strip() and l.get().strip():
                max_list.append(f"{d.get()} - {float(l.get())}")
        max_text = "; ".join(max_list)

        # ===== QUAN TRẮC =====
        obs_date = entry_obs_date.get()
        obs_7 = float(entry_7.get())
        obs_13 = float(entry_13.get())

        for time, level in [("07:00", obs_7), ("13:00", obs_13)]:
            if level < spillway:
                status = "Đúng quy trình vận hành"
                tag = "dung"
            else:
                status = "Sai quy trình vận hành"
                tag = "sai"

            tree.insert(
                "",
                "end",
                values=(
                    obs_date,
                    time,
                    level,
                    max_text,
                    MNDBT,
                    MNDGC,
                    dead,
                    spillway,
                    status
                ),
                tags=(tag,)
            )

    except ValueError:
        messagebox.showerror("Lỗi", "Vui lòng nhập đầy đủ và đúng định dạng số")

def xoa_bang_phim_delete(event):
    selected = tree.selection()
    if not selected:
        return
    if messagebox.askyesno("Xác nhận", "Bạn có chắc muốn xóa dòng đã chọn không?"):
        for item in selected:
            tree.delete(item)

def xuat_word():
    if not tree.get_children():
        messagebox.showwarning("Thông báo", "Không có dữ liệu để xuất")
        return

    file_path = filedialog.asksaveasfilename(
        title="Chọn nơi lưu file Word",
        defaultextension=".docx",
        filetypes=[("Word Document", "*.docx")],
        initialfile="Thong_ke_van_hanh_ho_chua.docx"
    )

    if not file_path:
        return

    doc = Document()

    title = doc.add_heading("BẢNG THỐNG KÊ VẬN HÀNH HỒ CHỨA", level=1)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_paragraph("")

    columns = tree["columns"]
    table = doc.add_table(rows=1, cols=len(columns))
    table.style = "Table Grid"

    hdr_cells = table.rows[0].cells
    for i, col in enumerate(columns):
        hdr_cells[i].text = col

    for row_id in tree.get_children():
        values = tree.item(row_id)["values"]
        row_cells = table.add_row().cells
        for i, val in enumerate(values):
            row_cells[i].text = str(val)

    doc.save(file_path)

    messagebox.showinfo("Hoàn thành", f"Đã xuất file Word:\n{file_path}")

# ================== GIAO DIỆN ==================

root = tk.Tk()
root.title("THỐNG KÊ VẬN HÀNH HỒ CHỨA")
root.geometry("1500x720")

# ===== THÔNG SỐ CỐ ĐỊNH =====
frame_const = tk.LabelFrame(root, text="THÔNG SỐ CỐ ĐỊNH", padx=10, pady=5)
frame_const.pack(fill="x", padx=10, pady=5)

def add_const(label, col):
    tk.Label(frame_const, text=label).grid(row=0, column=col)
    e = tk.Entry(frame_const, width=12)
    e.grid(row=0, column=col + 1)
    return e

entry_mndbt = add_const("MNDBT (m)", 0)
entry_mndgc = add_const("MNDGC – Lũ thiết kế (m)", 2)
entry_dead = add_const("Mực nước chết (m)", 4)
entry_spillway = add_const("Cao trình ngưỡng tràn (m)", 6)

# ===== MỰC NƯỚC CAO NHẤT =====
frame_max = tk.LabelFrame(root, text="MỰC NƯỚC CAO NHẤT (tối đa 6 ngày)", padx=10, pady=5)
frame_max.pack(fill="x", padx=10, pady=5)

max_entries = []

tk.Label(frame_max, text="Ngày").grid(row=0, column=0)
tk.Label(frame_max, text="Mực nước (m)").grid(row=0, column=1)

for i in range(6):
    d = tk.Entry(frame_max, width=10)
    l = tk.Entry(frame_max, width=10)
    d.grid(row=i + 1, column=0, padx=5, pady=2)
    l.grid(row=i + 1, column=1, padx=5, pady=2)
    max_entries.append((d, l))

# ===== QUAN TRẮC =====
frame_obs = tk.LabelFrame(root, text="SỐ LIỆU QUAN TRẮC", padx=10, pady=5)
frame_obs.pack(fill="x", padx=10, pady=5)

tk.Label(frame_obs, text="Ngày").grid(row=0, column=0)
entry_obs_date = tk.Entry(frame_obs, width=10)
entry_obs_date.grid(row=0, column=1)

tk.Label(frame_obs, text="07:00").grid(row=0, column=2)
entry_7 = tk.Entry(frame_obs, width=10)
entry_7.grid(row=0, column=3)

tk.Label(frame_obs, text="13:00").grid(row=0, column=4)
entry_13 = tk.Entry(frame_obs, width=10)
entry_13.grid(row=0, column=5)

tk.Button(
    frame_obs,
    text="THÊM DỮ LIỆU",
    command=them_du_lieu,
    bg="#d4edda",
    font=("Arial", 10, "bold")
).grid(row=0, column=6, padx=10)

tk.Button(
    frame_obs,
    text="XUẤT WORD",
    command=xuat_word,
    bg="#cce5ff",
    font=("Arial", 10, "bold")
).grid(row=0, column=7, padx=10)

# ===== BẢNG =====
columns = (
    "Ngày quan trắc", "Giờ", "Mực nước quang trắc (m)",
    "Mực nước cao nhất (Ngày - m)",
    "MNDBT (m)", "MNDGC (m)", "Mực nước chết (m)", "Ngưỡng tràn (m)",
    "Đánh giá"
)

tree = ttk.Treeview(root, columns=columns, show="headings", height=12)
for col in columns:
    tree.heading(col, text=col)
    tree.column(col, anchor="center", width=170)

tree.pack(fill="both", expand=True, padx=10, pady=10)

tree.tag_configure("dung", foreground="green")
tree.tag_configure("sai", foreground="red")

tree.bind("<Delete>", xoa_bang_phim_delete)

root.mainloop()
