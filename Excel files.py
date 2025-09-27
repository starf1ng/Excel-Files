import tkinter as tk
from tkinter import filedialog
from tkinter import messagebox
import pandas as pd

file1_path = ""
file2_path = ""


def load_file1():
    global file1_path
    file1_path = filedialog.askopenfilename(
        filetypes=[("Excel files", "*.xlsx;*.xls")])
    label_file1.config(text=file1_path)

def load_file2():
    global file2_path
    file2_path = filedialog.askopenfilename(
        filetypes=[("Excel files", "*.xlsx;*.xls")])
    label_file2.config(text=file2_path)

def merge_files():
    try:
        df1 = pd.read_excel(file1_path)
        df2 = pd.read_excel(file2_path)

        df_combined = pd.concat([df1, df2], ignore_index=True)

        save_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx;*.xls")])
        if save_path:
            df_combined.to_excel(save_path, index=False)
            messagebox.showinfo("Успех", "Файлы успешно объединены и сохранены!")
    except Exception as e:
        messagebox.showerror("Ошибка", f"Что-то пошло не так:\n{e}")


root = tk.Tk()
root.title("Объединение Excel файлов")
root.geometry("450x250")


btn_load1 = tk.Button(root, text="Выбрать первый файл", command=load_file1)
btn_load1.pack(pady=10)

label_file1 = tk.Label(root, text="Файл 1 не выбран")
label_file1.pack()


btn_load2 = tk.Button(root, text="Выбрать второй файл", command=load_file2)
btn_load2.pack(pady=10)

label_file2 = tk.Label(root, text="Файл 2 не выбран")
label_file2.pack()

btn_merge = tk.Button(root, text="Объединить файлы", command=merge_files)
btn_merge.pack(pady=20)

root.mainloop()

