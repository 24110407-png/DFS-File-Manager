# =========================================================
# DFS SMART FILE MANAGER - PROFESSIONAL EDITION
# Responsive Professional UI
# DFS Algorithm + Charts + History + Drag Drop + Report
# =========================================================

import os
import shutil
import sqlite3
import threading
import time

from datetime import datetime

import tkinter as tk
from tkinter import *
from tkinter import ttk, filedialog, messagebox
from tkinter.scrolledtext import ScrolledText

# =========================================================
# DRAG & DROP
# =========================================================
from tkinterdnd2 import *

# =========================================================
# CHARTS
# =========================================================
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.figure import Figure

# =========================================================
# WORD EXPORT
# =========================================================
from docx import Document

# =========================================================
# COLORS
# =========================================================
BG_COLOR = "#F4F7FB"
CARD_COLOR = "#FFFFFF"

PRIMARY = "#2563EB"
PRIMARY_HOVER = "#1D4ED8"

SUCCESS = "#22C55E"
WARNING = "#F59E0B"
ERROR = "#EF4444"

TEXT_DARK = "#111827"
TEXT_LIGHT = "#6B7280"

BORDER = "#E5E7EB"

LOG_BG = "#0F172A"
LOG_TEXT = "#E2E8F0"

ACCENT = "#3B82F6"

# =========================================================
# DATABASE
# =========================================================
conn = sqlite3.connect("scan_history.db")

cursor = conn.cursor()

cursor.execute("""
CREATE TABLE IF NOT EXISTS history (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    folder TEXT,
    total_files INTEGER,
    scan_time TEXT
)
""")

conn.commit()

# =========================================================
# FILE TYPES
# =========================================================
FILE_TYPES = {
    "Images": [".png", ".jpg", ".jpeg", ".gif", ".bmp", ".webp"],
    "Documents": [".pdf", ".docx", ".doc", ".txt", ".pptx", ".xlsx"],
    "Videos": [".mp4", ".avi", ".mkv", ".mov"],
    "Music": [".mp3", ".wav", ".flac"],
    "Code": [".py", ".cpp", ".c", ".java", ".js", ".html", ".css"],
    "Archives": [".zip", ".rar", ".7z"],
    "Programs": [".exe", ".msi"]
}

# =========================================================
# VARIABLES
# =========================================================
moved_files = []

skipped_files = []

total_scanned = 0

selected_folder = ""

stats = {
    "Images": 0,
    "Documents": 0,
    "Videos": 0,
    "Music": 0,
    "Code": 0,
    "Archives": 0,
    "Programs": 0,
    "Others": 0
}

# =========================================================
# APP
# =========================================================
app = TkinterDnD.Tk()

app.title("DFS Smart File Manager")

app.geometry("1500x920")

app.minsize(1250, 780)

app.configure(bg=BG_COLOR)

# =========================================================
# SCROLL SYSTEM
# =========================================================
main_canvas = Canvas(
    app,
    bg=BG_COLOR,
    highlightthickness=0
)

main_canvas.pack(
    side=LEFT,
    fill=BOTH,
    expand=True
)

scrollbar = Scrollbar(
    app,
    orient=VERTICAL,
    command=main_canvas.yview
)

scrollbar.pack(
    side=RIGHT,
    fill=Y
)

main_canvas.configure(
    yscrollcommand=scrollbar.set
)

main_frame = Frame(
    main_canvas,
    bg=BG_COLOR
)

canvas_window = main_canvas.create_window(
    (0, 0),
    window=main_frame,
    anchor="n"
)

def configure_scroll(event):

    main_canvas.configure(
        scrollregion=main_canvas.bbox("all")
    )

main_frame.bind(
    "<Configure>",
    configure_scroll
)

def resize_canvas(event):

    canvas_width = event.width

    max_width = 1450

    new_width = min(canvas_width, max_width)

    main_canvas.itemconfig(
        canvas_window,
        width=new_width
    )

    x_position = max(
        (canvas_width - new_width) // 2,
        0
    )

    main_canvas.coords(
        canvas_window,
        x_position,
        0
    )

main_canvas.bind(
    "<Configure>",
    resize_canvas
)

def mouse_scroll(event):

    main_canvas.yview_scroll(
        int(-1 * (event.delta / 120)),
        "units"
    )

main_canvas.bind_all(
    "<MouseWheel>",
    mouse_scroll
)

# =========================================================
# FUNCTIONS
# =========================================================
def add_log(message, tag="info"):

    log_box.insert(
        END,
        message + "\n",
        tag
    )

    log_box.see(END)

    app.update()

# =========================================================
# UPDATE BAR CHART
# =========================================================
def update_chart():

    for widget in chart_frame.winfo_children():
        widget.destroy()

    figure = Figure(
        figsize=(5, 4),
        dpi=100
    )

    ax = figure.add_subplot(111)

    categories = list(stats.keys())

    values = list(stats.values())

    ax.bar(categories, values)

    ax.set_title(
        "File Statistics",
        fontsize=12
    )

    ax.tick_params(
        axis='x',
        rotation=15
    )

    figure.patch.set_facecolor("#FFFFFF")

    ax.set_facecolor("#FFFFFF")

    ax.spines['top'].set_visible(False)

    ax.spines['right'].set_visible(False)

    canvas = FigureCanvasTkAgg(
        figure,
        master=chart_frame
    )

    canvas.draw()

    canvas.get_tk_widget().pack(
        fill=BOTH,
        expand=True
    )

# =========================================================
# UPDATE PIE CHART
# =========================================================
def update_pie_chart():

    for widget in pie_chart_frame.winfo_children():
        widget.destroy()

    figure = Figure(
        figsize=(4, 4),
        dpi=100
    )

    ax = figure.add_subplot(111)

    categories = []
    values = []

    for key, value in stats.items():

        if value > 0:

            categories.append(key)

            values.append(value)

    if len(values) > 0:

        ax.pie(
            values,
            labels=categories,
            autopct='%1.1f%%'
        )

    ax.set_title("File Distribution")

    canvas = FigureCanvasTkAgg(
        figure,
        master=pie_chart_frame
    )

    canvas.draw()

    canvas.get_tk_widget().pack(
        fill=BOTH,
        expand=True
    )

# =========================================================
# UPDATE STATS
# =========================================================
def update_statistics(scan_time):

    scanned_value.config(
        text=str(total_scanned)
    )

    moved_value.config(
        text=str(len(moved_files))
    )

    error_value.config(
        text=str(len(skipped_files))
    )

    time_value.config(
        text=f"{scan_time}s"
    )

# =========================================================
# EXPORT REPORT
# =========================================================
def export_word_report(folder):

    document = Document()

    document.add_heading(
        'DFS FILE MANAGER REPORT',
        level=1
    )

    document.add_paragraph(
        f"Folder: {folder}"
    )

    document.add_paragraph(
        f"Total Scanned: {total_scanned}"
    )

    document.add_paragraph(
        f"Moved Files: {len(moved_files)}"
    )

    document.add_paragraph(
        f"Errors: {len(skipped_files)}"
    )

    document.add_heading(
        'Moved Files',
        level=2
    )

    for item in moved_files:

        document.add_paragraph(item)

    report_path = os.path.join(
        folder,
        "DFS_Report.docx"
    )

    document.save(report_path)

# =========================================================
# LOAD HISTORY
# =========================================================
def load_history():

    history_listbox.delete(
        0,
        END
    )

    cursor.execute("""
    SELECT folder, total_files, scan_time
    FROM history
    ORDER BY id DESC
    """)

    rows = cursor.fetchall()

    for row in rows:

        folder_name = os.path.basename(row[0])

        text = f"{row[2]} | {folder_name} | {row[1]} files"

        history_listbox.insert(
            END,
            text
        )

# =========================================================
# SEARCH HISTORY
# =========================================================
def search_history():

    keyword = search_entry.get().lower()

    history_listbox.delete(
        0,
        END
    )

    cursor.execute("""
    SELECT folder, total_files, scan_time
    FROM history
    ORDER BY id DESC
    """)

    rows = cursor.fetchall()

    for row in rows:

        folder_name = os.path.basename(row[0])

        text = f"{row[2]} | {folder_name} | {row[1]} files"

        if keyword in text.lower():

            history_listbox.insert(
                END,
                text
            )

# =========================================================
# MOVE FILE
# =========================================================
def move_file_safe(
    file_path,
    destination_folder,
    folder_name
):

    try:

        file_name = os.path.basename(file_path)

        destination_path = os.path.join(
            destination_folder,
            file_name
        )

        counter = 1

        original_name, extension = os.path.splitext(file_name)

        while os.path.exists(destination_path):

            new_name = f"{original_name}_{counter}{extension}"

            destination_path = os.path.join(
                destination_folder,
                new_name
            )

            counter += 1

        shutil.move(
            file_path,
            destination_path
        )

        moved_files.append(destination_path)

        add_log(
            f"✔ Moved: {file_name} → {folder_name}",
            "success"
        )

    except:

        skipped_files.append(file_path)

        add_log(
            f"✖ Error: {file_path}",
            "warning"
        )

# =========================================================
# ORGANIZE FILE
# =========================================================
def organize_file(file_path, base_folder):

    extension = os.path.splitext(file_path)[1].lower()

    moved = False

    for folder_name, extensions in FILE_TYPES.items():

        if extension in extensions:

            destination_folder = os.path.join(
                base_folder,
                folder_name
            )

            os.makedirs(
                destination_folder,
                exist_ok=True
            )

            move_file_safe(
                file_path,
                destination_folder,
                folder_name
            )

            stats[folder_name] += 1

            moved = True

            break

    if not moved:

        other_folder = os.path.join(
            base_folder,
            "Others"
        )

        os.makedirs(
            other_folder,
            exist_ok=True
        )

        move_file_safe(
            file_path,
            other_folder,
            "Others"
        )

        stats["Others"] += 1

# =========================================================
# DFS
# =========================================================
def dfs(folder_path, base_folder):

    global total_scanned

    try:

        items = os.listdir(folder_path)

    except:

        return

    for item in items:

        full_path = os.path.join(
            folder_path,
            item
        )

        if os.path.isdir(full_path):

            folder_name = os.path.basename(full_path)

            if folder_name in FILE_TYPES.keys():
                continue

            if folder_name == "Others":
                continue

            add_log(
                f"📂 Enter Folder: {folder_name}",
                "info"
            )

            dfs(
                full_path,
                base_folder
            )

        elif os.path.isfile(full_path):

            total_scanned += 1

            organize_file(
                full_path,
                base_folder
            )

            update_chart()

            update_pie_chart()

# =========================================================
# PROCESS FOLDER
# =========================================================
def process_folder(folder):

    global moved_files
    global skipped_files
    global total_scanned
    global selected_folder

    selected_folder = folder

    moved_files = []

    skipped_files = []

    total_scanned = 0

    for key in stats:
        stats[key] = 0

    progress["value"] = 0

    log_box.delete(
        1.0,
        END
    )

    status_label.config(
        text="Scanning files..."
    )

    app.update()

    start_time = time.time()

    dfs(
        folder,
        folder
    )

    for i in range(101):

        progress["value"] = i

        app.update_idletasks()

        time.sleep(0.01)

    end_time = time.time()

    scan_time = round(
        end_time - start_time,
        2
    )

    update_statistics(scan_time)

    export_word_report(folder)

    current_time = datetime.now().strftime(
        "%d/%m/%Y %H:%M:%S"
    )

    cursor.execute("""
    INSERT INTO history(folder, total_files, scan_time)
    VALUES (?, ?, ?)
    """, (
        folder,
        total_scanned,
        current_time
    ))

    conn.commit()

    load_history()

    status_label.config(
        text="Completed successfully"
    )

    messagebox.showinfo(
        "Done",
        "Files organized successfully!"
    )

# =========================================================
# THREAD
# =========================================================
def start_scan_thread(folder):

    scan_thread = threading.Thread(
        target=process_folder,
        args=(folder,)
    )

    scan_thread.start()

# =========================================================
# SELECT FOLDER
# =========================================================
def select_folder():

    folder_selected = filedialog.askdirectory()

    if folder_selected:

        start_scan_thread(folder_selected)

# =========================================================
# DROP FOLDER
# =========================================================
def drop_folder(event):

    folder_path = event.data

    folder_path = folder_path.replace("{", "")

    folder_path = folder_path.replace("}", "")

    start_scan_thread(folder_path)

# =========================================================
# HEADER
# =========================================================
header = Frame(
    main_frame,
    bg=BG_COLOR
)

header.pack(
    fill="x",
    padx=30,
    pady=(25, 10)
)

title = Label(
    header,
    text="DFS Smart File Manager",
    font=("Segoe UI", 32, "bold"),
    bg=BG_COLOR,
    fg=TEXT_DARK
)

title.pack(anchor="w")

subtitle = Label(
    header,
    text="Professional DFS-based File Organization System",
    font=("Segoe UI", 11),
    bg=BG_COLOR,
    fg=TEXT_LIGHT
)

subtitle.pack(anchor="w")

# =========================================================
# MAIN CONTAINER
# =========================================================
main_container = Frame(
    main_frame,
    bg=BG_COLOR
)

main_container.pack(
    fill=BOTH,
    expand=True,
    padx=25,
    pady=10
)

# =========================================================
# RESPONSIVE GRID
# =========================================================
main_container.grid_columnconfigure(
    0,
    weight=3
)

main_container.grid_columnconfigure(
    1,
    weight=2
)

main_container.grid_rowconfigure(
    0,
    weight=1
)

# =========================================================
# LEFT PANEL
# =========================================================
left_panel = Frame(
    main_container,
    bg=CARD_COLOR,
    highlightbackground=BORDER,
    highlightthickness=1
)

left_panel.grid(
    row=0,
    column=0,
    sticky="nsew",
    padx=(0, 12)
)

left_panel.grid_columnconfigure(
    0,
    weight=1
)

left_panel.grid_rowconfigure(
    5,
    weight=1
)

# =========================================================
# RIGHT PANEL
# =========================================================
right_panel = Frame(
    main_container,
    bg=BG_COLOR
)

right_panel.grid(
    row=0,
    column=1,
    sticky="nsew"
)

right_panel.grid_columnconfigure(
    0,
    weight=1
)

# =========================================================
# BUTTON
# =========================================================
select_button = Button(
    left_panel,
    text="Select Folder",
    font=("Segoe UI", 13, "bold"),
    bg=PRIMARY,
    fg="white",
    relief="flat",
    pady=12,
    cursor="hand2",
    command=select_folder
)

select_button.pack(
    fill="x",
    padx=25,
    pady=(25, 15)
)

# =========================================================
# DROP ZONE
# =========================================================
drop_frame = Frame(
    left_panel,
    bg="#DBEAFE",
    highlightbackground=PRIMARY,
    highlightthickness=2,
    height=120
)

drop_frame.pack(
    fill="x",
    padx=25,
    pady=(0, 20)
)

drop_label = Label(
    drop_frame,
    text="📂 Drag & Drop Folder Here",
    font=("Segoe UI", 15, "bold"),
    bg="#DBEAFE",
    fg=PRIMARY
)

drop_label.place(
    relx=0.5,
    rely=0.5,
    anchor="center"
)

drop_frame.drop_target_register(DND_FILES)

drop_frame.dnd_bind(
    "<<Drop>>",
    drop_folder
)

# =========================================================
# STATUS
# =========================================================
status_label = Label(
    left_panel,
    text="Ready to scan",
    font=("Segoe UI", 11),
    bg=CARD_COLOR,
    fg=TEXT_LIGHT
)

status_label.pack(
    anchor="w",
    padx=25
)

# =========================================================
# PROGRESS BAR
# =========================================================
style = ttk.Style()

style.theme_use("default")

style.configure(
    "modern.Horizontal.TProgressbar",
    troughcolor="#E5E7EB",
    background=SUCCESS,
    thickness=18
)

progress = ttk.Progressbar(
    left_panel,
    style="modern.Horizontal.TProgressbar",
    orient="horizontal",
    mode="determinate"
)

progress.pack(
    fill="x",
    padx=25,
    pady=20
)

# =========================================================
# LOG TITLE
# =========================================================
log_title = Label(
    left_panel,
    text="Activity Log",
    font=("Segoe UI", 13, "bold"),
    bg=CARD_COLOR,
    fg=TEXT_DARK
)

log_title.pack(
    anchor="w",
    padx=25,
    pady=(0, 10)
)

# =========================================================
# LOG BOX
# =========================================================
log_box = ScrolledText(
    left_panel,
    bg=LOG_BG,
    fg=LOG_TEXT,
    insertbackground="white",
    font=("Consolas", 10),
    relief="flat",
    height=18
)

log_box.pack(
    fill=BOTH,
    expand=True,
    padx=25,
    pady=(0, 25)
)

log_box.tag_config(
    "success",
    foreground="#7CFC00"
)

log_box.tag_config(
    "info",
    foreground="#38BDF8"
)

log_box.tag_config(
    "warning",
    foreground="#FACC15"
)

# =========================================================
# STATS CARD
# =========================================================
stats_card = Frame(
    right_panel,
    bg=CARD_COLOR,
    highlightbackground=BORDER,
    highlightthickness=1
)

stats_card.grid(
    row=0,
    column=0,
    sticky="nsew",
    pady=(0, 12)
)

stats_title = Label(
    stats_card,
    text="Statistics",
    font=("Segoe UI", 17, "bold"),
    bg=CARD_COLOR,
    fg=TEXT_DARK
)

stats_title.pack(
    anchor="w",
    padx=20,
    pady=20
)

# =========================================================
# CREATE STAT
# =========================================================
def create_stat(parent, title_text):

    frame = Frame(
        parent,
        bg=CARD_COLOR
    )

    frame.pack(
        fill="x",
        padx=20,
        pady=8
    )

    title = Label(
        frame,
        text=title_text,
        font=("Segoe UI", 10),
        bg=CARD_COLOR,
        fg=TEXT_LIGHT
    )

    title.pack(anchor="w")

    value = Label(
        frame,
        text="0",
        font=("Segoe UI", 22, "bold"),
        bg=CARD_COLOR,
        fg=TEXT_DARK
    )

    value.pack(anchor="w")

    return value

# =========================================================
# STATS VALUES
# =========================================================
scanned_value = create_stat(
    stats_card,
    "Total Scanned"
)

moved_value = create_stat(
    stats_card,
    "Moved Files"
)

error_value = create_stat(
    stats_card,
    "Errors"
)

time_value = create_stat(
    stats_card,
    "Scan Time"
)

# =========================================================
# BAR CHART
# =========================================================
chart_card = Frame(
    right_panel,
    bg=CARD_COLOR,
    highlightbackground=BORDER,
    highlightthickness=1
)

chart_card.grid(
    row=1,
    column=0,
    sticky="nsew",
    pady=(0, 12)
)

chart_title = Label(
    chart_card,
    text="Bar Chart Statistics",
    font=("Segoe UI", 15, "bold"),
    bg=CARD_COLOR,
    fg=TEXT_DARK
)

chart_title.pack(
    anchor="w",
    padx=20,
    pady=20
)

chart_frame = Frame(
    chart_card,
    bg="white"
)

chart_frame.pack(
    fill=BOTH,
    expand=True,
    padx=15,
    pady=(0, 15)
)

# =========================================================
# PIE CHART
# =========================================================
pie_chart_card = Frame(
    right_panel,
    bg=CARD_COLOR,
    highlightbackground=BORDER,
    highlightthickness=1
)

pie_chart_card.grid(
    row=2,
    column=0,
    sticky="nsew"
)

pie_title = Label(
    pie_chart_card,
    text="Pie Chart Distribution",
    font=("Segoe UI", 15, "bold"),
    bg=CARD_COLOR,
    fg=TEXT_DARK
)

pie_title.pack(
    anchor="w",
    padx=20,
    pady=20
)

pie_chart_frame = Frame(
    pie_chart_card,
    bg="white"
)

pie_chart_frame.pack(
    fill=BOTH,
    expand=True,
    padx=15,
    pady=(0, 15)
)

# =========================================================
# HISTORY PANEL
# =========================================================
history_frame = Frame(
    main_frame,
    bg=CARD_COLOR,
    highlightbackground=BORDER,
    highlightthickness=1
)

history_frame.pack(
    fill=BOTH,
    expand=True,
    padx=25,
    pady=(15, 20)
)

history_title = Label(
    history_frame,
    text="Scan History",
    font=("Segoe UI", 17, "bold"),
    bg=CARD_COLOR,
    fg=TEXT_DARK
)

history_title.pack(
    anchor="w",
    padx=20,
    pady=(20, 10)
)

# =========================================================
# SEARCH
# =========================================================
search_frame = Frame(
    history_frame,
    bg=CARD_COLOR
)

search_frame.pack(
    fill="x",
    padx=20
)

search_entry = Entry(
    search_frame,
    font=("Segoe UI", 11),
    relief="flat",
    bg="#F3F4F6"
)

search_entry.pack(
    side=LEFT,
    fill="x",
    expand=True,
    ipady=8
)

search_button = Button(
    search_frame,
    text="Search",
    bg=PRIMARY,
    fg="white",
    relief="flat",
    padx=15,
    command=search_history
)

search_button.pack(
    side=LEFT,
    padx=10
)

# =========================================================
# HISTORY LIST
# =========================================================
history_listbox = Listbox(
    history_frame,
    height=10,
    bg="#F9FAFB",
    fg=TEXT_DARK,
    font=("Consolas", 11),
    selectbackground=ACCENT,
    bd=0
)

history_listbox.pack(
    fill=BOTH,
    expand=True,
    padx=20,
    pady=15
)

# =========================================================
# FOOTER
# =========================================================
footer = Label(
    main_frame,
    text="DFS Smart File Manager • Professional Edition",
    font=("Segoe UI", 10),
    bg=BG_COLOR,
    fg=TEXT_LIGHT
)

footer.pack(
    pady=(0, 20)
)

# =========================================================
# LOAD HISTORY
# =========================================================
load_history()

# =========================================================
# RUN
# =========================================================
app.mainloop()