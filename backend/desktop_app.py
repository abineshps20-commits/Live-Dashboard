import customtkinter as ctk
from tkinter import filedialog, messagebox
from tkinter.scrolledtext import ScrolledText
import threading
import time
import os

from processor import process_dashboard


ctk.set_appearance_mode("Light")
ctk.set_default_color_theme("blue")


class DashboardApp:

    def __init__(self):

        self.root = ctk.CTk()

        self.root.title("CBA Dashboard Automation")
        self.root.geometry("1100x800")
        self.root.resizable(False, False)

        self.cancel_requested = False
        self.processing_thread = None

        self.files = {
            "Dashboard": "",
            "Risk": "",
            "Migration": "",
            "Excluded": "",
            "Status": ""
        }

        self.entries = {}

        self.create_ui()

    ############################################################

    def create_ui(self):

        header = ctk.CTkLabel(
            self.root,
            text="CBA Dashboard Automation",
            font=("Segoe UI", 28, "bold")
        )

        header.pack(pady=20)

        subtitle = ctk.CTkLabel(
            self.root,
            text="Risk • Migration • Excluded • Status Processing",
            font=("Segoe UI", 14)
        )

        subtitle.pack(pady=(0, 15))

        upload_frame = ctk.CTkFrame(self.root)
        upload_frame.pack(fill="x", padx=20, pady=10)

        self.add_file_row(upload_frame, "Dashboard")
        self.add_file_row(upload_frame, "Risk")
        self.add_file_row(upload_frame, "Migration")
        self.add_file_row(upload_frame, "Excluded")
        self.add_file_row(upload_frame, "Status")

        ########################################################

        button_frame = ctk.CTkFrame(
            self.root,
            fg_color="transparent"
        )

        button_frame.pack(pady=20)

        self.generate_btn = ctk.CTkButton(
            button_frame,
            text="Generate Dashboard",
            width=180,
            height=40,
            command=self.start_processing
        )

        self.generate_btn.grid(
            row=0,
            column=0,
            padx=10
        )

        self.cancel_btn = ctk.CTkButton(
            button_frame,
            text="Cancel",
            width=180,
            height=40,
            fg_color="#F57C00",
            hover_color="#E65100",
            command=self.cancel_processing
        )

        self.cancel_btn.grid(
            row=0,
            column=1,
            padx=10
        )

        self.reset_btn = ctk.CTkButton(
            button_frame,
            text="Reset",
            width=180,
            height=40,
            fg_color="#D32F2F",
            hover_color="#B71C1C",
            command=self.reset
        )

        self.reset_btn.grid(
            row=0,
            column=2,
            padx=10
        )

        ########################################################

        self.progress = ctk.CTkProgressBar(
            self.root,
            width=1000
        )

        self.progress.pack(
            pady=10,
            padx=20
        )

        self.progress.set(0)

        self.status_label = ctk.CTkLabel(
            self.root,
            text="Ready",
            font=("Segoe UI", 16, "bold")
        )

        self.status_label.pack()

        ########################################################

        log_label = ctk.CTkLabel(
            self.root,
            text="Processing Log",
            font=("Segoe UI", 16, "bold")
        )

        log_label.pack(pady=(15, 5))

        self.log = ScrolledText(
            self.root,
            height=15,
            width=140
        )

        self.log.pack(
            padx=20,
            pady=10
        )

        ########################################################

        self.time_label = ctk.CTkLabel(
            self.root,
            text="Processing Time : --"
        )

        self.time_label.pack(pady=5)

        self.output_label = ctk.CTkLabel(
            self.root,
            text="Output File : --",
            wraplength=1000
        )

        self.output_label.pack(pady=5)

    ############################################################

    def add_file_row(self, parent, name):

        row = len(self.entries)

        label = ctk.CTkLabel(
            parent,
            text=f"{name} File",
            width=150,
            anchor="w",
            font=("Segoe UI", 13, "bold")
        )

        label.grid(
            row=row,
            column=0,
            padx=10,
            pady=10,
            sticky="w"
        )

        entry = ctk.CTkEntry(
            parent,
            width=700
        )

        entry.grid(
            row=row,
            column=1,
            padx=10,
            pady=10
        )

        self.entries[name] = entry

        browse_btn = ctk.CTkButton(
            parent,
            text="Browse",
            width=120,
            command=lambda n=name: self.browse(n)
        )

        browse_btn.grid(
            row=row,
            column=2,
            padx=10
        )

    ############################################################

    def browse(self, key):

        file_path = filedialog.askopenfilename(
            filetypes=[
                ("Excel Files", "*.xlsx")
            ]
        )

        if not file_path:
            return

        self.files[key] = file_path

        self.entries[key].delete(
            0,
            "end"
        )

        self.entries[key].insert(
            0,
            file_path
        )

    ############################################################

    def write_log(self, text):

        timestamp = time.strftime("%H:%M:%S")

        self.log.insert(
            "end",
            f"[{timestamp}] {text}\n"
        )

        self.log.see("end")

    ############################################################

    def update_progress(self, value, message=""):

        self.progress.set(value)

        if message:
            self.status_label.configure(
                text=message
            )

    ############################################################

    def start_processing(self):

        if not self.files["Dashboard"]:

            messagebox.showerror(
                "Missing File",
                "Dashboard file is mandatory."
            )

            return

        self.cancel_requested = False

        self.processing_thread = threading.Thread(
            target=self.process,
            daemon=True
        )

        self.processing_thread.start()

    ############################################################

    def cancel_processing(self):

        self.cancel_requested = True

        self.write_log(
            "Cancellation requested..."
        )

        self.status_label.configure(
            text="Cancelling..."
        )

    ############################################################

    def process(self):

        self.generate_btn.configure(
            state="disabled"
        )

        self.progress.set(0)

        self.log.delete(
            "1.0",
            "end"
        )

        start_time = time.time()

        try:

            dashboard = self.files["Dashboard"]
            risk = self.files["Risk"]
            migration = self.files["Migration"]
            excluded = self.files["Excluded"]
            status = self.files["Status"]

            self.write_log(
                "Dashboard loaded."
            )

            self.update_progress(
                0.10,
                "Loading Files..."
            )

            ####################################################

            output_folder = os.path.join(
                os.path.dirname(dashboard),
                "output"
            )

            os.makedirs(
                output_folder,
                exist_ok=True
            )

            output_file = os.path.join(
                output_folder,
                "Dashboard_Output.xlsx"
            )

            ####################################################

            workbook = process_dashboard(
                dashboard_path=dashboard,
                risk_path=risk,
                migration_path=migration,
                excluded_path=excluded,
                status_path=status,
                progress_callback=self.update_progress,
                log_callback=self.write_log,
                cancel_check=lambda: self.cancel_requested
            )

            if self.cancel_requested:

                self.write_log(
                    "Processing cancelled."
                )

                self.status_label.configure(
                    text="Cancelled"
                )

                return

            workbook.save(
                output_file
            )

            elapsed = round(
                time.time() - start_time,
                2
            )

            self.progress.set(1)

            self.status_label.configure(
                text="Completed"
            )

            self.time_label.configure(
                text=f"Processing Time : {elapsed} Seconds"
            )

            self.output_label.configure(
                text=f"Output File : {output_file}"
            )

            self.write_log(
                "Dashboard generated successfully."
            )

            messagebox.showinfo(
                "Success",
                "Dashboard generated successfully."
            )

        except Exception as ex:

            self.write_log(
                f"ERROR : {str(ex)}"
            )

            messagebox.showerror(
                "Error",
                str(ex)
            )

            self.status_label.configure(
                text="Failed"
            )

        finally:

            self.generate_btn.configure(
                state="normal"
            )

    ############################################################

    def reset(self):

        self.cancel_requested = False

        for key in self.entries:

            self.entries[key].delete(
                0,
                "end"
            )

            self.files[key] = ""

        self.progress.set(0)

        self.log.delete(
            "1.0",
            "end"
        )

        self.status_label.configure(
            text="Ready"
        )

        self.time_label.configure(
            text="Processing Time : --"
        )

        self.output_label.configure(
            text="Output File : --"
        )

    ############################################################

    def run(self):

        self.root.mainloop()


############################################################

if __name__ == "__main__":

    app = DashboardApp()

    app.run()

