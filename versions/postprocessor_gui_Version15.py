from pathlib import Path
from datetime import datetime
import json
import threading
import traceback
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from postprocessor_core import main_process

SETTINGS_FILE = Path(__file__).resolve().parent / "postprocessor_settings.json"


class PostprocessorGUI(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Patatita Postprocessor V1.1")
        self.geometry("980x780")

        self.target_path = tk.StringVar()
        self.piezo_info_path = tk.StringVar()
        self.update_path = tk.StringVar()
        self.plot_output_path = tk.StringVar()

        self.initial_day = tk.StringVar(value="31")
        self.initial_month = tk.StringVar(value="12")
        self.initial_year = tk.StringVar(value="2016")

        self.use_piezo_info_file = tk.BooleanVar(value=True)
        self.only_update_file = tk.BooleanVar(value=True)
        self.plot_sensor_elevation = tk.BooleanVar(value=True)
        self.split_zones = tk.BooleanVar(value=True)
        self.plot_obs = tk.BooleanVar(value=True)

        self._build_ui()
        self.load_settings()
        self.protocol("WM_DELETE_WINDOW", self.on_close)

    def _build_ui(self):
        main = ttk.Frame(self, padding=10)
        main.pack(fill="both", expand=True)

        files = ttk.LabelFrame(main, text="Rutas", padding=10)
        files.pack(fill="x", pady=5)

        self._row(files, "Target file", self.target_path, 0, self.browse_target)
        self._row(files, "Piezo info", self.piezo_info_path, 1, self.browse_piezo)
        self._row(files, "Update output", self.update_path, 2, self.browse_update)
        self._row(files, "Chart output", self.plot_output_path, 3, self.browse_plot)

        date_frame = ttk.LabelFrame(main, text="Initial date", padding=10)
        date_frame.pack(fill="x", pady=5)

        ttk.Label(date_frame, text="Day").grid(row=0, column=0, sticky="w", padx=5, pady=4)
        ttk.Entry(date_frame, textvariable=self.initial_day, width=8).grid(row=0, column=1, padx=5, pady=4)

        ttk.Label(date_frame, text="Month").grid(row=0, column=2, sticky="w", padx=5, pady=4)
        ttk.Entry(date_frame, textvariable=self.initial_month, width=8).grid(row=0, column=3, padx=5, pady=4)

        ttk.Label(date_frame, text="Year").grid(row=0, column=4, sticky="w", padx=5, pady=4)
        ttk.Entry(date_frame, textvariable=self.initial_year, width=10).grid(row=0, column=5, padx=5, pady=4)

        opts = ttk.LabelFrame(main, text="Opciones", padding=10)
        opts.pack(fill="x", pady=5)

        ttk.Checkbutton(opts, text="Usar piezo info file", variable=self.use_piezo_info_file).grid(row=0, column=0, sticky="w", padx=5, pady=3)
        ttk.Checkbutton(opts, text="Only update file", variable=self.only_update_file).grid(row=0, column=1, sticky="w", padx=5, pady=3)
        ttk.Checkbutton(opts, text="Plot sensor elevation", variable=self.plot_sensor_elevation).grid(row=1, column=0, sticky="w", padx=5, pady=3)
        ttk.Checkbutton(opts, text="Split zones", variable=self.split_zones).grid(row=1, column=1, sticky="w", padx=5, pady=3)
        ttk.Checkbutton(opts, text="Plot obs", variable=self.plot_obs).grid(row=2, column=0, sticky="w", padx=5, pady=3)

        buttons = ttk.Frame(main)
        buttons.pack(fill="x", pady=10)

        self.run_button = ttk.Button(buttons, text="Run", command=self.on_run)
        self.run_button.pack(side="left")

        ttk.Button(buttons, text="Clear log", command=self.clear_log).pack(side="left", padx=10)

        self.progress = ttk.Progressbar(buttons, mode="indeterminate", length=220)
        self.progress.pack(side="left", padx=20)

        log_frame = ttk.LabelFrame(main, text="Log", padding=10)
        log_frame.pack(fill="both", expand=True, pady=5)

        self.log_text = tk.Text(log_frame, wrap="word")
        self.log_text.pack(side="left", fill="both", expand=True)

        scroll = ttk.Scrollbar(log_frame, command=self.log_text.yview)
        scroll.pack(side="right", fill="y")
        self.log_text.configure(yscrollcommand=scroll.set)

    def _row(self, parent, label, var, row, cmd):
        ttk.Label(parent, text=label, width=15).grid(row=row, column=0, sticky="w", padx=5, pady=4)
        ttk.Entry(parent, textvariable=var, width=90).grid(row=row, column=1, sticky="we", padx=5, pady=4)
        ttk.Button(parent, text="Browse", command=cmd).grid(row=row, column=2, padx=5, pady=4)
        parent.columnconfigure(1, weight=1)

    def browse_target(self):
        path = filedialog.askopenfilename(filetypes=[("CSV files", "*.csv"), ("All files", "*.*")])
        if path:
            self.target_path.set(path)

    def browse_piezo(self):
        path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")])
        if path:
            self.piezo_info_path.set(path)

    def browse_update(self):
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx")])
        if path:
            self.update_path.set(path)

    def browse_plot(self):
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx")])
        if path:
            self.plot_output_path.set(path)

    def log(self, msg):
        self.log_text.insert("end", msg)
        self.log_text.see("end")
        self.update_idletasks()

    def clear_log(self):
        self.log_text.delete("1.0", "end")

    def _settings_vars(self):
        return {
            "target_path": self.target_path,
            "piezo_info_path": self.piezo_info_path,
            "update_path": self.update_path,
            "plot_output_path": self.plot_output_path,
            "initial_day": self.initial_day,
            "initial_month": self.initial_month,
            "initial_year": self.initial_year,
            "use_piezo_info_file": self.use_piezo_info_file,
            "only_update_file": self.only_update_file,
            "plot_sensor_elevation": self.plot_sensor_elevation,
            "split_zones": self.split_zones,
            "plot_obs": self.plot_obs,
        }

    def save_settings(self):
        data = {name: var.get() for name, var in self._settings_vars().items()}
        try:
            SETTINGS_FILE.write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")
        except OSError:
            pass  # no bloquear la ejecución/cierre si no se puede guardar

    def load_settings(self):
        if not SETTINGS_FILE.exists():
            return
        try:
            data = json.loads(SETTINGS_FILE.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            return
        for name, var in self._settings_vars().items():
            if name in data:
                try:
                    var.set(data[name])
                except tk.TclError:
                    pass

    def on_close(self):
        self.save_settings()
        self.destroy()

    def collect_config(self):
        if not self.target_path.get():
            raise ValueError("Debes seleccionar el target file.")

        if self.use_piezo_info_file.get() and not self.piezo_info_path.get():
            raise ValueError("Debes seleccionar el piezo info file.")

        if self.only_update_file.get() and not self.update_path.get():
            raise ValueError("Debes seleccionar el update output.")

        if not self.only_update_file.get() and not self.plot_output_path.get():
            raise ValueError("Debes seleccionar el chart output.")

        try:
            initial_date = datetime(
                int(self.initial_year.get()),
                int(self.initial_month.get()),
                int(self.initial_day.get()),
            )
        except ValueError:
            raise ValueError("Initial date inválida. Usa día, mes y año válidos.")

        return {
            "target_path": Path(self.target_path.get()),
            "piezo_info_path": Path(self.piezo_info_path.get()) if self.piezo_info_path.get() else None,
            "update_path": Path(self.update_path.get()) if self.update_path.get() else None,
            "plot_output_path": Path(self.plot_output_path.get()) if self.plot_output_path.get() else None,
            "initial_date": initial_date,
            "use_piezo_info_file": self.use_piezo_info_file.get(),
            "only_update_file": self.only_update_file.get(),
            "plot_sensor_elevation": self.plot_sensor_elevation.get(),
            "split_zones": self.split_zones.get(),
            "plot_obs": self.plot_obs.get(),
            "chart_title_font": "Arial",
            "chart_title_size": 1600,
            "chart_title_bold": True,
            "scale_y_axis": True,
            "scale_y_axis_min_ajust": 200,
            "scale_y_axis_max_ajust": 200,
            "y_title": "Water Level (m amsl)",
            "y_title_font": "Arial",
            "y_title_size": 1100,
            "y_title_bold": True,
            "y_label_font": "Arial",
            "y_label_size": 1000,
            "x_max": 46388,
            "x_min": 42735,
            "x_mayor_unit": 365.25,
            "x_time_unit": "days",
            "x_label_format": "yyyy",
            "x_title_font": "Arial",
            "x_title_size": 1000,
            "legend_pos": "b",
            "legend_font": "Arial",
            "legend_bold": False,
            "number_of_lines": 10,
        }

    def set_running(self, running: bool):
        self.run_button.config(state="disabled" if running else "normal")
        if running:
            self.progress.start(10)
        else:
            self.progress.stop()

    def on_run(self):
        try:
            config = self.collect_config()
        except Exception as e:
            messagebox.showerror("Error", str(e))
            return

        self.save_settings()

        self.set_running(True)
        self.clear_log()
        self.log("Iniciando...\n")

        def worker():
            try:
                main_process(config, self.log)
                messagebox.showinfo("Éxito", "Proceso completado correctamente.")
            except Exception:
                self.log("\nERROR:\n")
                self.log(traceback.format_exc())
                messagebox.showerror("Error", "Ocurrió un error durante la ejecución.")
            finally:
                self.set_running(False)

        threading.Thread(target=worker, daemon=True).start()


if __name__ == "__main__":
    app = PostprocessorGUI()
    app.mainloop()