import os
import shutil
import tkinter as tk
from tkinter import filedialog, messagebox
from workflow_io import show_workflow_io
from xlwings_functions import open_with_xlwings, is_excel_alive
import xlwings as xw
from typing import Optional

app: Optional[xw.App] = None
book: xw.book = None
sheets = None
project_data = None
state = {"project_data": None}

APP_TITLE = "CHJ ProGen"

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DOCS_DIR = os.path.join(BASE_DIR, "docs")
BLANK_TEMPLATE = os.path.join(DOCS_DIR, "blank_template.xlsx")      # blank template param passed to save_template()
EXAMPLE_TEMPLATE = os.path.join(DOCS_DIR, "example_template.xlsx")  # example template param passed to save_template()


def select_excel_file() -> Optional[str]:                                    # prompt user where existing Excel file is
    path = filedialog.askopenfilename(
        title="Select Excel file",
        filetypes=[("Excel Workbook", "*.xlsx")],                   # only allow file types .xlsx
    )
    return path or None


def save_template(src_path: str, default_name: str) -> Optional[str]:        # get template file 
    if not os.path.exists(src_path):                                # check if file is in directory
        messagebox.showerror(
            "Template not found",
            f"Missing template file: {src_path}",
        )
        return None

    dst_path = filedialog.asksaveasfilename(                        # ask user where to save template
        title="Save template",
        defaultextension=".xlsx",
        initialfile=default_name,
        filetypes=[("Excel Workbook", "*.xlsx")],
    )
    if not dst_path:
        return None

    try:
        shutil.copyfile(src_path, dst_path)
        messagebox.showinfo("Saved", f"Template saved to:\n{dst_path}")
        return dst_path     # return template file path
    except OSError as exc:
        messagebox.showerror("Save failed", str(exc))
        return None


def center_window(window, w:int, h:int):
    window.update_idletasks()
    x = (window.winfo_screenwidth() // 2) - w//2
    y = (window.winfo_screenheight() // 2) - h//2
    window.geometry(f"{w}x{h}+{x}+{y}")


def start_excel_watch(root: tk.Tk, app: xw.App, book: xw.Book, on_excel_closed_cb) -> None:
    def check():
        if not is_excel_alive(app, book):
            on_excel_closed_cb()
            return
        root.after(1000, check)

    root.after(1000, check)


def main() -> None:
    selected_path = None                # path of Excel file
    root = tk.Tk()
    root.title(APP_TITLE)
    root.resizable(False, False)

    def reset_excel_state():
        global app, book, sheets, project_data
        project_data = None
        app = None
        book = None
        sheets = None
        state["project_data"] = None

    def close_excel_if_open():
        try:
            if book:
                book.close()
            if app:
                app.quit()
        except Exception:
            pass

    def on_close():                     # close Excel xlwings book/app on close
        close_excel_if_open()
        reset_excel_state()
        root.destroy()

    root.protocol("WM_DELETE_WINDOW", on_close)

    def show_home():
        root.resizable(False, False)
        for child in root.winfo_children():
            child.destroy()

        wrapper = tk.Frame(root, padx=16, pady=16)
        wrapper.pack(fill=tk.BOTH, expand=True)

        title = tk.Label(wrapper, text=APP_TITLE, font=("Helvetica", 16, "bold"))
        title.pack(anchor="w", pady=(0, 12))

        button_row = tk.Frame(wrapper)
        button_row.pack(anchor="w")

        def on_select():                # handler that sets selected_path after user selects file
            global app, book, sheets, project_data
            nonlocal selected_path
            path = select_excel_file()
            if path:
                selected_path = path
                app, book, sheets = open_with_xlwings(path) # open file with xlwings
                project_data = None
                state["project_data"] = None
                show_workflow_io(
                    root,
                    wrapper,
                    app,
                    book,
                    sheets,
                    state,
                    on_close_excel=lambda: (
                        close_excel_if_open(),
                        reset_excel_state(),
                        show_home(),
                    ),
                )  # open new window with buttons
                start_excel_watch(
                    root,
                    app,
                    book,
                    lambda: (
                        reset_excel_state(),
                        show_home(),
                    ),
                )

        def on_blank():                 # sets selected_path after user chooses where to save blank_template.xlsx    # handler that sets selected_path after user selects file
            global app, book, sheets, project_data
            nonlocal selected_path
            path = save_template(BLANK_TEMPLATE, "blank_template.xlsx")
            if path:
                selected_path = path
                app, book, sheets = open_with_xlwings(path) # open file with xlwings
                project_data = None
                state["project_data"] = None
                show_workflow_io(
                    root,
                    wrapper,
                    app,
                    book,
                    sheets,
                    state,
                    on_close_excel=lambda: (
                        close_excel_if_open(),
                        reset_excel_state(),
                        show_home(),
                    ),
                )  # open new window with buttons
                start_excel_watch(
                    root,
                    app,
                    book,
                    lambda: (
                        reset_excel_state(),
                        show_home(),
                    ),
                )
        
        def on_example():               # sets selected_path after user chooses where to save example_template.xlsx    # handler that sets selected_path after user selects file
            global app, book, sheets, project_data
            nonlocal selected_path
            path = save_template(EXAMPLE_TEMPLATE, "example_template.xlsx")
            if path:
                selected_path = path
                app, book, sheets = open_with_xlwings(path) # open file with xlwings
                project_data = None
                state["project_data"] = None
                show_workflow_io(
                    root,
                    wrapper,
                    app,
                    book,
                    sheets,
                    state,
                    on_close_excel=lambda: (
                        close_excel_if_open(),
                        reset_excel_state(),
                        show_home(),
                    ),
                )  # open new window with buttons
                start_excel_watch(
                    root,
                    app,
                    book,
                    lambda: (
                        reset_excel_state(),
                        show_home(),
                    ),
                )

        select_button = tk.Button(
            button_row,
            text="Select Excel file",
            width=16,
            command=on_select           # call handler fn defined above
        )
        select_button.pack(side=tk.LEFT)

        blank_button = tk.Button(
            button_row,
            text="Blank Template",
            width=14,
            command=on_blank                # call handler fn defined above
        )
        blank_button.pack(side=tk.LEFT, padx=(8, 0))

        example_button = tk.Button(
            button_row,
            text="Example Template",
            width=14,
            command=on_example              # call handler fn defined above
        )
        example_button.pack(side=tk.LEFT, padx=(8, 0))
        center_window(root, 550, 160)       # set screen size and load in center of users display

    show_home()
    root.mainloop()


if __name__ == "__main__":
    main()
