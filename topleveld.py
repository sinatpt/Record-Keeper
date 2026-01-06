from tkinter import *
from tkinter import ttk, messagebox
import openpyxl
import jdatetime
import os
filename = "sina.xlsx"
top_window = None
selected_item = None
def toplevel_1(root):
    global top_window, selected_item

    if top_window and top_window.winfo_exists():
        top_window.lift()
        return

    top_window = Toplevel(root)
    top_window.title("ثبت اطلاعات")
    top_window.geometry("1200x1200")
  


    def on_close():
        global top_window, selected_item
        top_window.destroy()
        top_window = None
        selected_item = None

    top_window.protocol("WM_DELETE_WINDOW", on_close)

    top_window.columnconfigure(0, weight=3)
    top_window.columnconfigure(1, weight=2)


    frame_left = LabelFrame(top_window, text="رکوردهای ثبت شده", font=("Arial", 11, "bold"))
    frame_left.grid(row=0, column=0, padx=10, pady=10, sticky="nsew")

    tree = ttk.Treeview(
        frame_left,
        columns=("id", "name", "family", "age", "date"),
        show="headings"
    )
    tree["displaycolumns"] = ("date", "age", "family", "name", "id")
    tree.pack(expand=True, fill="both")
    headings = [
    ("id", "ردیف"),
    ("name", "نام"),
    ("family", "نام خانوادگی"),
    ("age", "سن"),
    ("date", "تاریخ")
    ]

    for col, txt in headings:
      tree.heading(col, text=txt, anchor=E)  
      tree.column(col, anchor=E)             
      if col in ("id", "age"):
         tree.column(col, width=50)  
    frame_right = LabelFrame(top_window, text="فرم اطلاعات", font=("Arial", 11, "bold"))
    frame_right.grid(row=0, column=1, padx=10, pady=10, sticky="n")

    Label(frame_right, text="نام").grid(row=0, column=0, sticky=E, pady=8)
    entry_name = Entry(frame_right, width=25)
    entry_name.grid(row=0, column=1)
    entry_name.bind("<Return>", lambda event: entry_family.focus())

    Label(frame_right, text="نام خانوادگی").grid(row=1, column=0, sticky=E, pady=8)
    entry_family = Entry(frame_right, width=25)
    entry_family.grid(row=1, column=1)
    entry_family.bind("<Return>", lambda event: entry_age.focus())

    Label(frame_right, text="سن").grid(row=2, column=0, sticky=E, pady=8)
    entry_age = Entry(frame_right, width=25)
    entry_age.grid(row=2, column=1)
    entry_age.bind("<Return>", lambda event: save_new())

    def load_data():
        tree.delete(*tree.get_children())
        if not os.path.exists(filename):
            return
        wb = openpyxl.load_workbook(filename)
        ws = wb.active
        for row in ws.iter_rows(min_row=2, values_only=True):
            tree.insert("", END, values=row)
        num_rows = len(tree.get_children())
        tree["height"] = min(num_rows, 20)

    def clear_form():
        entry_name.delete(0, END)
        entry_family.delete(0, END)
        entry_age.delete(0, END)
        entry_name.focus() 
        global selected_item
        selected_item = None

    def on_select(event):
        global selected_item
        selected_item = tree.focus()
        values = tree.item(selected_item, "values")
        if values:
            entry_name.delete(0, END)
            entry_family.delete(0, END)
            entry_age.delete(0, END)

            entry_name.insert(0, values[1])
            entry_family.insert(0, values[2])
            entry_age.insert(0, values[3])

    tree.bind("<<TreeviewSelect>>", on_select)
    tree.bind("<Delete>", lambda event: delete_record())


    def get_next_id(ws):
        ids = [row[0].value for row in ws.iter_rows(min_row=2) if row[0].value]
        return max(ids, default=0) + 1

    def save_new():
        name = entry_name.get().strip()
        family = entry_family.get().strip()
        age = entry_age.get().strip()

        if not name or not family or not age.isdigit():
            messagebox.showerror("خطا", "اطلاعات معتبر وارد کنید")
            return

        date = jdatetime.datetime.now().strftime("%Y/%m/%d %H:%M")

        if os.path.exists(filename):
            wb = openpyxl.load_workbook(filename)
            ws = wb.active
        else:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append(["ID", "نام", "نام خانوادگی", "سن", "تاریخ"])

        new_id = get_next_id(ws)
        ws.append([new_id, name, family, age, date])
        wb.save(filename)
        entry_name.focus() 

        load_data()
        clear_form()


    def update_record():
        global selected_item
        if not selected_item:
            messagebox.showwarning("هشدار", "رکوردی انتخاب نشده")
            return

        name = entry_name.get().strip()
        family = entry_family.get().strip()
        age = entry_age.get().strip()

        if not name or not family or not age.isdigit():
            messagebox.showerror("خطا", "اطلاعات معتبر وارد کنید")
            return

        old_values = tree.item(selected_item, "values")
        if old_values[1] == name and old_values[2] == family and old_values[3] == age:
            messagebox.showinfo("اطلاع", "هیچ تغییری اعمال نشده")
            return

        item_id = int(old_values[0])
        wb = openpyxl.load_workbook(filename)
        ws = wb.active

        for row in ws.iter_rows(min_row=2):
            if row[0].value == item_id:
                row[1].value = name
                row[2].value = family
                row[3].value = age
                break

        wb.save(filename)
        load_data()
        clear_form()


    def delete_record():
        global selected_item
        if not selected_item:
            messagebox.showwarning("هشدار", "رکوردی انتخاب نشده")
            return

        item_id = int(tree.item(selected_item, "values")[0])
        wb = openpyxl.load_workbook(filename)
        ws = wb.active


        for i, row in enumerate(ws.iter_rows(min_row=2), start=2):
            if row[0].value == item_id:
                ws.delete_rows(i)
                break

        wb.save(filename)
        load_data()
        clear_form()

    frame_btn = Frame(frame_right)
    frame_btn.grid(row=3, column=0, columnspan=2, pady=20)

    Button(frame_btn, text="ذخیره جدید",bg="#51FF00" ,width=15, command=save_new).grid(row=0, column=0, padx=5)
    Button(frame_btn, text="ویرایش",bg="#03D2EE", width=15, command=update_record).grid(row=0, column=1, padx=5)
    Button(frame_btn, text="حذف",bg="#FF051E", width=15, command=delete_record).grid(row=0, column=2, padx=5)

    load_data()
