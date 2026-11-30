import os
import threading
import subprocess
import time
import customtkinter as ctk

from tkinter import filedialog, messagebox
from tkinterdnd2 import DND_FILES, TkinterDnD

# =========================================================
# APP CONFIG
# =========================================================

APP_NAME = "Python to APP Builder"
VERSION = "v3.0 Professional"

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

# FIX SCALING
ctk.set_widget_scaling(0.9)
ctk.set_window_scaling(0.9)

# =========================================================
# MAIN APPLICATION
# =========================================================

class App(TkinterDnD.Tk):

    def __init__(self):

        super().__init__()

        # =================================================
        # WINDOW
        # =================================================

        self.title(APP_NAME)
        self.geometry("1400x920")
        self.minsize(1250, 850)

        self.configure(bg="#0d1117")

        # =================================================
        # VARIABLES
        # =================================================

        self.selected_file = ""
        self.icon_path = ""
        self.start_time = None
        self.building = False

        # =================================================
        # MAIN APPLICATION DIRECTORY
        # =================================================

        self.main_dir = r"k:\Extras\APPLICATION"

        # CREATE MAIN FOLDER
        os.makedirs(self.main_dir, exist_ok=True)

        self.setup_ui()

    # =====================================================
    # UI SETUP
    # =====================================================

    def setup_ui(self):

        # =================================================
        # HEADER
        # =================================================

        header = ctk.CTkFrame(
            self,
            fg_color="#081226",
            corner_radius=20,
            height=120
        )
        header.pack(fill="x", padx=20, pady=15)

        title = ctk.CTkLabel(
            header,
            text="Python to EXE Builder",
            font=("Segoe UI", 36, "bold")
        )
        title.pack(anchor="w", padx=20, pady=(20, 5))

        subtitle = ctk.CTkLabel(
            header,
            text="Professional Python Application Compiler",
            font=("Segoe UI", 16)
        )
        subtitle.pack(anchor="w", padx=20)

        version = ctk.CTkLabel(
            header,
            text=VERSION,
            text_color="#4da3ff",
            font=("Segoe UI", 14)
        )
        version.pack(anchor="e", padx=20, pady=15)

        # =================================================
        # MAIN CONTENT
        # =================================================

        content = ctk.CTkFrame(
            self,
            fg_color="transparent"
        )
        content.pack(fill="both", expand=True, padx=20, pady=10)

        # =================================================
        # LEFT PANEL
        # =================================================

        left_panel = ctk.CTkScrollableFrame(
            content,
            width=360,
            corner_radius=20,
            fg_color="#1e1e1e"
        )
        left_panel.pack(side="left", fill="y", padx=(0, 10))

        # =================================================
        # FILE SECTION
        # =================================================

        file_title = ctk.CTkLabel(
            left_panel,
            text="Select Python File",
            font=("Segoe UI", 22, "bold")
        )
        file_title.pack(pady=(25, 15))

        self.drop_area = ctk.CTkLabel(
            left_panel,
            text="Drag & Drop Python File Here\n\nOR\n\nClick Select Button",
            width=320,
            height=160,
            fg_color="#1c2b45",
            corner_radius=15,
            font=("Segoe UI", 15)
        )
        self.drop_area.pack(padx=20, pady=10)

        # DRAG DROP
        self.drop_area.drop_target_register(DND_FILES)
        self.drop_area.dnd_bind("<<Drop>>", self.drop_file)

        # SELECT BUTTON
        select_btn = ctk.CTkButton(
            left_panel,
            text="Select Python File",
            height=45,
            font=("Segoe UI", 15, "bold"),
            command=self.select_file
        )
        select_btn.pack(fill="x", padx=20, pady=10)

        # FILE LABEL
        self.file_label = ctk.CTkLabel(
            left_panel,
            text="No file selected",
            wraplength=300,
            justify="center"
        )
        self.file_label.pack(padx=20, pady=10)

        # =================================================
        # BUILD OPTIONS
        # =================================================

        options_title = ctk.CTkLabel(
            left_panel,
            text="Build Options",
            font=("Segoe UI", 22, "bold")
        )
        options_title.pack(pady=(25, 15))

        # ONE FILE
        self.onefile_var = ctk.BooleanVar(value=True)

        onefile_checkbox = ctk.CTkCheckBox(
            left_panel,
            text="One File Build",
            variable=self.onefile_var
        )
        onefile_checkbox.pack(anchor="w", padx=20, pady=5)

        # CONSOLE MODE
        self.console_var = ctk.BooleanVar(value=False)

        console_checkbox = ctk.CTkCheckBox(
            left_panel,
            text="Console Mode",
            variable=self.console_var
        )
        console_checkbox.pack(anchor="w", padx=20, pady=5)

        # =================================================
        # EXE NAME
        # =================================================

        exe_label = ctk.CTkLabel(
            left_panel,
            text="Executable Name",
            font=("Segoe UI", 14)
        )
        exe_label.pack(anchor="w", padx=20, pady=(20, 5))

        self.exe_name = ctk.CTkEntry(
            left_panel,
            placeholder_text="Enter EXE Name",
            height=40
        )
        self.exe_name.pack(fill="x", padx=20)

        # =================================================
        # ICON BUTTON
        # =================================================

        icon_btn = ctk.CTkButton(
            left_panel,
            text="Select Icon",
            height=42,
            command=self.select_icon
        )
        icon_btn.pack(fill="x", padx=20, pady=20)

        # =================================================
        # BUILD BUTTON
        # =================================================

        self.build_btn = ctk.CTkButton(
            left_panel,
            text="BUILD EXE",
            height=55,
            font=("Segoe UI", 20, "bold"),
            fg_color="#2563eb",
            hover_color="#1d4ed8",
            command=self.start_build
        )
        self.build_btn.pack(fill="x", padx=20, pady=(10, 30))

        # =================================================
        # RIGHT PANEL
        # =================================================

        right_panel = ctk.CTkFrame(
            content,
            corner_radius=20,
            fg_color="#242424"
        )
        right_panel.pack(side="right", fill="both", expand=True)

        # STATUS LABEL
        self.status_label = ctk.CTkLabel(
            right_panel,
            text="Waiting...",
            font=("Segoe UI", 22, "bold"),
            text_color="#4da3ff"
        )
        self.status_label.pack(anchor="w", padx=20, pady=(20, 10))

        # PROGRESS BAR
        self.progress = ctk.CTkProgressBar(
            right_panel,
            progress_color="#2563eb",
            height=15
        )
        self.progress.pack(fill="x", padx=20)

        self.progress.set(0)

        # TIMER
        self.timer_label = ctk.CTkLabel(
            right_panel,
            text="Elapsed Time: 0s",
            font=("Segoe UI", 14)
        )
        self.timer_label.pack(anchor="w", padx=20, pady=10)

        # LOG TITLE
        logs_title = ctk.CTkLabel(
            right_panel,
            text="Build Logs",
            font=("Segoe UI", 22, "bold")
        )
        logs_title.pack(anchor="w", padx=20, pady=(5, 10))

        # LOG BOX
        self.logs = ctk.CTkTextbox(
            right_panel,
            corner_radius=15,
            font=("Consolas", 13)
        )
        self.logs.pack(fill="both", expand=True, padx=20, pady=10)

        # BOTTOM BUTTONS
        bottom_frame = ctk.CTkFrame(
            right_panel,
            fg_color="transparent"
        )
        bottom_frame.pack(fill="x", padx=20, pady=(0, 20))

        # CLEAR LOGS
        clear_btn = ctk.CTkButton(
            bottom_frame,
            text="Clear Logs",
            width=130,
            command=self.clear_logs
        )
        clear_btn.pack(side="left", padx=5)

        # RUN EXE
        run_btn = ctk.CTkButton(
            bottom_frame,
            text="Run EXE",
            width=130,
            fg_color="#16a34a",
            hover_color="#15803d",
            command=self.run_exe
        )
        run_btn.pack(side="right", padx=5)

        # OPEN OUTPUT
        open_btn = ctk.CTkButton(
            bottom_frame,
            text="Open Output Folder",
            width=180,
            command=self.open_output
        )
        open_btn.pack(side="right", padx=5)

    # =====================================================
    # SELECT FILE
    # =====================================================

    def select_file(self):

        file_path = filedialog.askopenfilename(
            filetypes=[("Python Files", "*.py")]
        )

        if file_path:

            self.selected_file = file_path

            self.file_label.configure(text=file_path)

    # =====================================================
    # DRAG DROP
    # =====================================================

    def drop_file(self, event):

        file_path = event.data.strip("{}")

        if file_path.endswith(".py"):

            self.selected_file = file_path

            self.file_label.configure(text=file_path)

    # =====================================================
    # SELECT ICON
    # =====================================================

    def select_icon(self):

        icon = filedialog.askopenfilename(
            filetypes=[("ICO Files", "*.ico"),("ICO Files","*.jpg"),("ICO Files","*.png")]
        )

        if icon:

            self.icon_path = icon

            self.logs.insert(
                "end",
                f"Icon Selected: {icon}\n"
            )

    # =====================================================
    # CLEAR LOGS
    # =====================================================

    def clear_logs(self):

        self.logs.delete("1.0", "end")

    # =====================================================
    # GET APP FOLDER
    # =====================================================

    def get_app_folder(self):

        exe_name = self.exe_name.get().strip()

        # IF NO EXE NAME
        if not exe_name:

            exe_name = os.path.splitext(
                os.path.basename(self.selected_file)
            )[0]

        # APP DIRECTORY
        app_folder = os.path.join(
            self.main_dir,
            exe_name
        )

        build_dir = os.path.join(app_folder, "build")
        dist_dir = os.path.join(app_folder, "dist")
        spec_dir = os.path.join(app_folder, "spec")

        # CREATE FOLDERS
        os.makedirs(app_folder, exist_ok=True)
        os.makedirs(build_dir, exist_ok=True)
        os.makedirs(dist_dir, exist_ok=True)
        os.makedirs(spec_dir, exist_ok=True)

        return app_folder, build_dir, dist_dir, spec_dir, exe_name

    # =====================================================
    # OPEN OUTPUT
    # =====================================================

    def open_output(self):

        try:

            _, _, dist_dir, _, _ = self.get_app_folder()

            if os.path.exists(dist_dir):

                os.startfile(dist_dir)

            else:

                messagebox.showerror(
                    "Error",
                    "Output folder not found."
                )

        except Exception as e:

            messagebox.showerror(
                "Error",
                str(e)
            )

    # =====================================================
    # RUN EXE
    # =====================================================

    def run_exe(self):

        try:

            _, _, dist_dir, _, exe_name = self.get_app_folder()

            exe_path = os.path.join(
                dist_dir,
                f"{exe_name}.exe"
            )

            if os.path.exists(exe_path):

                os.startfile(exe_path)

            else:

                messagebox.showerror(
                    "Error",
                    "EXE not found.\nPlease build first."
                )

        except Exception as e:

            messagebox.showerror(
                "Error",
                str(e)
            )

    # =====================================================
    # TIMER
    # =====================================================

    def update_timer(self):

        while self.building:

            elapsed = int(time.time() - self.start_time)

            self.timer_label.configure(
                text=f"Elapsed Time: {elapsed}s"
            )

            time.sleep(1)

    # =====================================================
    # START BUILD
    # =====================================================

    def start_build(self):

        if not self.selected_file:

            messagebox.showerror(
                "Error",
                "Please select a Python file."
            )
            return

        self.logs.delete("1.0", "end")

        self.building = True

        self.start_time = time.time()

        self.progress.start()

        self.status_label.configure(
            text="Initializing Build..."
        )

        self.build_btn.configure(
            state="disabled"
        )

        threading.Thread(
            target=self.update_timer,
            daemon=True
        ).start()

        threading.Thread(
            target=self.build_exe,
            daemon=True
        ).start()

    # =====================================================
    # BUILD EXE
    # =====================================================

    def build_exe(self):

        try:

            app_folder, build_dir, dist_dir, spec_dir, exe_name = self.get_app_folder()

            command = ["pyinstaller"]

            # ONE FILE
            if self.onefile_var.get():

                command.append("--onefile")

            # WINDOW MODE
            if not self.console_var.get():

                command.append("--windowed")

            # ICON
            if self.icon_path:

                command.extend([
                    "--icon",
                    self.icon_path
                ])

            # EXE NAME
            command.extend([
                "--name",
                exe_name
            ])

            # OUTPUT PATHS
            command.extend([
                "--distpath",
                dist_dir
            ])

            command.extend([
                "--workpath",
                build_dir
            ])

            command.extend([
                "--specpath",
                spec_dir
            ])

            # PYTHON FILE
            command.append(self.selected_file)

            # SHOW COMMAND
            self.logs.insert(
                "end",
                f"Running Command:\n{' '.join(command)}\n\n"
            )

            # START BUILD
            process = subprocess.Popen(
                command,
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                text=True
            )

            # LIVE LOGS
            for line in process.stdout:

                self.logs.insert("end", line)
                self.logs.see("end")

                if "Analyzing" in line:

                    self.status_label.configure(
                        text="Analyzing Dependencies..."
                    )

                elif "Building EXE" in line:

                    self.status_label.configure(
                        text="Generating EXE..."
                    )

                elif "completed successfully" in line.lower():

                    self.status_label.configure(
                        text="Build Completed!"
                    )

            process.wait()

            self.progress.stop()

            self.building = False

            # SUCCESS
            if process.returncode == 0:

                self.status_label.configure(
                    text="Build Complete!"
                )

                self.logs.insert(
                    "end",
                    "\n========================================\n"
                )

                self.logs.insert(
                    "end",
                    "BUILD SUCCESSFUL\n"
                )

                self.logs.insert(
                    "end",
                    f"APP FOLDER:\n{app_folder}\n\n"
                )

                self.logs.insert(
                    "end",
                    f"EXE LOCATION:\n{dist_dir}\n"
                )

                self.logs.insert(
                    "end",
                    "========================================\n"
                )

                messagebox.showinfo(
                    "Success",
                    f"EXE generated successfully!\n\nSaved To:\n{dist_dir}"
                )

            else:

                self.status_label.configure(
                    text="Build Failed!"
                )

                messagebox.showerror(
                    "Error",
                    "Build failed.\nCheck logs."
                )

        except Exception as e:

            self.progress.stop()

            self.building = False

            messagebox.showerror(
                "Error",
                str(e)
            )

        self.build_btn.configure(
            state="normal"
        )

# =========================================================
# RUN APP
# =========================================================

if __name__ == "__main__":

    app = App()
    app.mainloop()