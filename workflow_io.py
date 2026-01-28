import tkinter as tk
from tkinter import messagebox
from tkinter import ttk
import xlwings_functions as xlfn


def show_workflow_io(root: tk.Tk, start_frame, app, book, sheets, state, on_close_excel) -> None:
    start_frame.destroy()

    root.geometry("550x550")
    root.resizable(False, True)

    workflow_frame = tk.Frame(root, padx=16, pady=16)
    workflow_frame.pack(fill=tk.BOTH, expand=True)

    title_row = tk.Frame(workflow_frame)
    title_row.pack(fill="x", pady=(0, 8))

    title = tk.Label(title_row, text="Workflow IO", font=("Helvetica", 16, "bold"))
    title.pack(side="left", anchor="w")

    def on_close_clicked():
        if messagebox.askyesno("Close Excel", "Close the Excel file and return to the home screen?"):
            workflow_frame.destroy()
            on_close_excel()

    close_btn = tk.Button(title_row, text="Close Excel", command=on_close_clicked)
    close_btn.pack(side="right")

    btn_update = tk.Button(workflow_frame, text="Update (Load Workbook)")
    btn_update.pack(anchor="w", pady=(0, 8))

    # Treeview widget (UI only; population happens in xlwings_functions.py)
    tree_frame = tk.Frame(workflow_frame)
    tree_frame.pack(fill="both", expand=True)

    tree = ttk.Treeview(tree_frame, show="tree")
    tree.pack(side="left", fill="both", expand=True)

    scrollbar = ttk.Scrollbar(tree_frame, orient="vertical", command=tree.yview)
    scrollbar.pack(side="right", fill="y")
    tree.configure(yscrollcommand=scrollbar.set)

    def on_update():
        state["project_data"] = xlfn.load_all_project_data(sheets)
        xlfn.populate_project_treeview(tree, state["project_data"])

    btn_update.config(command=on_update)
