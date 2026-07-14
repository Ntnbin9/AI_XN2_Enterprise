import os
import customtkinter as ctk
from tkinter import messagebox

from settings import APP_TITLE, TEMPLATE_DIR, OUTPUT_DIR, DOCUMENT_TYPES
from document_engine import create_document, create_test_templates
from excel_ai import open_excel_test

ctk.set_appearance_mode("light")
ctk.set_default_color_theme("blue")

app = ctk.CTk()
app.title(APP_TITLE)
app.geometry("1120x720")

state = {"doc_type": "Tờ trình"}


def set_doc_type(doc_type: str):
    state["doc_type"] = doc_type
    label_title.configure(text=f"📄 {doc_type}")
    entry_vv.delete(0, "end")
    entry_vv.insert(0, "")
    textbox.delete("1.0", "end")
    textbox.insert("1.0", f"Nhập nội dung chính để tạo {doc_type.lower()}...")


def create_word():
    try:
        path = create_document(
            state["doc_type"],
            entry_kg.get(),
            entry_vv.get(),
            textbox.get("1.0", "end"),
            use_ai=chk_ai.get() == 1,
        )
        messagebox.showinfo("Thành công", f"Đã tạo văn bản:\n{path}")
    except Exception as e:
        messagebox.showerror("Lỗi tạo Word", str(e))


def open_templates():
    TEMPLATE_DIR.mkdir(parents=True, exist_ok=True)
    os.startfile(TEMPLATE_DIR)


def open_output():
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    os.startfile(OUTPUT_DIR)


def make_templates():
    create_test_templates()
    messagebox.showinfo("Hoàn thành", "Đã kiểm tra/tạo đủ mẫu Word trong thư mục templates.")


def chat_internal():
    messagebox.showinfo("Chat AI", "Bản này là Enterprise 1.0.1: đã có bộ soạn nghiệp vụ. Bước tiếp theo sẽ nối OpenAI API thật.")


# Layout
root = ctk.CTkFrame(app)
root.pack(fill="both", expand=True, padx=12, pady=12)

left = ctk.CTkFrame(root, width=240)
left.pack(side="left", fill="y", padx=(0, 12), pady=0)

right = ctk.CTkFrame(root)
right.pack(side="right", fill="both", expand=True)

ctk.CTkLabel(left, text="AI XN2\nEnterprise 1.0.1", font=("Arial", 22, "bold"), justify="left").pack(pady=18, padx=12)

ctk.CTkLabel(left, text="VĂN BẢN", font=("Arial", 14, "bold")).pack(anchor="w", padx=16, pady=(8, 4))
for doc_type in DOCUMENT_TYPES.keys():
    ctk.CTkButton(left, text=doc_type, command=lambda d=doc_type: set_doc_type(d), height=34).pack(fill="x", padx=12, pady=3)

ctk.CTkLabel(left, text="CÔNG CỤ", font=("Arial", 14, "bold")).pack(anchor="w", padx=16, pady=(16, 4))
ctk.CTkButton(left, text="Tạo/kiểm tra mẫu Word", command=make_templates, height=34).pack(fill="x", padx=12, pady=3)
ctk.CTkButton(left, text="Mở thư mục mẫu", command=open_templates, height=34).pack(fill="x", padx=12, pady=3)
ctk.CTkButton(left, text="Mở Output", command=open_output, height=34).pack(fill="x", padx=12, pady=3)
ctk.CTkButton(left, text="Excel AI test", command=open_excel_test, height=34).pack(fill="x", padx=12, pady=3)
ctk.CTkButton(left, text="Chat AI", command=chat_internal, height=34).pack(fill="x", padx=12, pady=3)

label_title = ctk.CTkLabel(right, text="📄 Tờ trình", font=("Arial", 26, "bold"))
label_title.pack(anchor="w", padx=18, pady=(18, 8))

form = ctk.CTkFrame(right)
form.pack(fill="x", padx=18, pady=8)

ctk.CTkLabel(form, text="Kính gửi:").grid(row=0, column=0, sticky="w", padx=10, pady=8)
entry_kg = ctk.CTkEntry(form, width=650)
entry_kg.grid(row=0, column=1, sticky="ew", padx=10, pady=8)
entry_kg.insert(0, "Ban Lãnh đạo Công ty")

ctk.CTkLabel(form, text="Về việc:").grid(row=1, column=0, sticky="w", padx=10, pady=8)
entry_vv = ctk.CTkEntry(form, width=650)
entry_vv.grid(row=1, column=1, sticky="ew", padx=10, pady=8)

form.grid_columnconfigure(1, weight=1)

ctk.CTkLabel(right, text="Nội dung chính:").pack(anchor="w", padx=18, pady=(12, 4))
textbox = ctk.CTkTextbox(right, font=("Arial", 14), height=280)
textbox.pack(fill="both", expand=True, padx=18, pady=(0, 8))
textbox.insert("1.0", "Nhập nội dung chính để tạo văn bản...")

bottom = ctk.CTkFrame(right)
bottom.pack(fill="x", padx=18, pady=(0, 18))
chk_ai = ctk.IntVar(value=1)
ctk.CTkCheckBox(bottom, text="AI viết nội dung theo văn phong XN2", variable=chk_ai).pack(side="left", padx=10, pady=10)
ctk.CTkButton(bottom, text="TẠO WORD", command=create_word, width=180, height=42).pack(side="right", padx=10, pady=10)

create_test_templates()
app.mainloop()
