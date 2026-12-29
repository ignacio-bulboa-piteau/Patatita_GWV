from pathlib import Path
from datetime import datetime
import json
import threading
import traceback
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from openpyxl.utils.datetime import to_excel

from postprocessor_core_Version23 import main_process, generate_piezo_info_from_target, update_chart_data

SETTINGS_FILE = Path(__file__).resolve().parent / "postprocessor_settings.json"


class PostprocessorGUI(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Patatita Postprocessor V1.1")
        self.geometry("980x800")

        self.target_path = tk.StringVar()
        self.piezo_info_path = tk.StringVar()
        self.update_path = tk.StringVar()
        self.plot_output_path = tk.StringVar()

        # Paths for the "Update file" section: the existing chart file to
        # update and the new chart file (with another name) that will be
        # generated using the data from "Update output".
        self.chart_to_update_path = tk.StringVar()
        self.updated_chart_output_path = tk.StringVar()

        self.initial_day = tk.StringVar(value="31")
        self.initial_month = tk.StringVar(value="12")
        self.initial_year = tk.StringVar(value="2016")

        self.use_piezo_info_file = tk.BooleanVar(value=True)
        self.only_update_file = tk.BooleanVar(value=True)
        self.plot_sensor_elevation = tk.BooleanVar(value=True)
        self.split_zones = tk.BooleanVar(value=True)
        self.plot_obs = tk.BooleanVar(value=True)

        # X axis chart configuration (date limits and major unit),
        # editable from the "Chart settings" button.
        self.x_min_day = tk.StringVar(value="31")
        self.x_min_month = tk.StringVar(value="12")
        self.x_min_year = tk.StringVar(value="2016")
        self.x_max_day = tk.StringVar(value="1")
        self.x_max_month = tk.StringVar(value="1")
        self.x_max_year = tk.StringVar(value="2027")
        self.x_major_unit = tk.StringVar(value="365.25")

        # Chart text labels and font sizes, editable from "Chart settings".
        self.y_axis_label = tk.StringVar(value="Water Level (m amsl)")
        self.y_axis_label_size = tk.StringVar(value="1100")
        self.x_axis_number_size = tk.StringVar(value="1000")
        self.y_axis_number_size = tk.StringVar(value="1000")
        self.chart_title_size = tk.StringVar(value="1600")
        self.legend_size = tk.StringVar(value="700")

        self._build_ui()
        self.load_settings()
        self.protocol("WM_DELETE_WINDOW", self.on_close)

    def _build_ui(self):
        main = ttk.Frame(self, padding=10)
        main.pack(fill="both", expand=True)

        files = ttk.LabelFrame(main, text="Paths", padding=10)
        files.pack(fill="x", pady=5)

        self._row(files, "Target file", self.target_path, 0, self.browse_target)
        self._row(files, "Piezo info", self.piezo_info_path, 1, self.browse_piezo)
        self._row(files, "Update output", self.update_path, 2, self.browse_update)
        self._row(files, "Chart output", self.plot_output_path, 3, self.browse_plot)

        ttk.Button(
            files,
            text="Generate piezo info from target",
            command=self.on_generate_piezo_info,
        ).grid(row=4, column=1, sticky="w", padx=5, pady=(0, 4))

        opts = ttk.LabelFrame(main, text="Options", padding=10)
        opts.pack(fill="x", pady=5)

        ttk.Checkbutton(opts, text="Use piezo info file", variable=self.use_piezo_info_file).grid(row=0, column=0, sticky="w", padx=5, pady=3)
        ttk.Checkbutton(opts, text="Only update file", variable=self.only_update_file).grid(row=0, column=1, sticky="w", padx=5, pady=3)
        ttk.Checkbutton(opts, text="Plot sensor elevation", variable=self.plot_sensor_elevation).grid(row=1, column=0, sticky="w", padx=5, pady=3)
        ttk.Checkbutton(opts, text="Split zones", variable=self.split_zones).grid(row=1, column=1, sticky="w", padx=5, pady=3)
        ttk.Checkbutton(opts, text="Plot obs", variable=self.plot_obs).grid(row=2, column=0, sticky="w", padx=5, pady=3)

        buttons = ttk.Frame(main)
        buttons.pack(fill="x", pady=10)

        self.run_button = ttk.Button(buttons, text="Run", command=self.on_run)
        self.run_button.pack(side="left")

        ttk.Button(buttons, text="Clear log", command=self.clear_log).pack(side="left", padx=10)

        ttk.Button(buttons, text="Chart settings", command=self.open_chart_settings).pack(side="left", padx=10)

        self.progress = ttk.Progressbar(buttons, mode="indeterminate", length=220)
        self.progress.pack(side="left", padx=20)

        update_frame = ttk.LabelFrame(main, text="Update file", padding=10)
        update_frame.pack(fill="x", pady=5)

        self._row(update_frame, "Chart to update", self.chart_to_update_path, 0, self.browse_chart_to_update)
        self._row(update_frame, "Updated chart output", self.updated_chart_output_path, 1, self.browse_updated_chart_output)

        ttk.Button(update_frame, text="Update file", command=self.on_update_file).grid(row=2, column=1, sticky="w", padx=5, pady=(4, 0))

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

    def on_generate_piezo_info(self):
        if not self.target_path.get():
            messagebox.showerror("Error", "You must select the target file first.")
            return

        target_path = Path(self.target_path.get())
        if not target_path.exists():
            messagebox.showerror("Error", f"The target file does not exist: {target_path}")
            return

        default_dir = str(target_path.parent) if target_path.parent.exists() else str(Path.cwd())
        save_path = filedialog.asksaveasfilename(
            title="Save piezo info file",
            initialdir=default_dir,
            initialfile="piezo_info_file.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
        )
        if not save_path:
            return

        self.set_running(True)
        self.log("Generating piezo info file from the target file...\n")

        def worker():
            try:
                generate_piezo_info_from_target(target_path, Path(save_path))
                self.log(f"Piezo info file generated: {save_path}\n")
                self.piezo_info_path.set(save_path)
                self.use_piezo_info_file.set(True)
                messagebox.showinfo("Success", "Piezo info file generated successfully.")
            except Exception:
                self.log("\nERROR:\n")
                self.log(traceback.format_exc())
                messagebox.showerror("Error", "An error occurred while generating the piezo info file.")
            finally:
                self.set_running(False)

        threading.Thread(target=worker, daemon=True).start()

    def browse_chart_to_update(self):
        path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")])
        if path:
            self.chart_to_update_path.set(path)

    def browse_updated_chart_output(self):
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx")])
        if path:
            self.updated_chart_output_path.set(path)

    def on_update_file(self):
        if not self.update_path.get():
            messagebox.showerror("Error", "You must provide the 'Update output' path.")
            return
        update_data_path = Path(self.update_path.get())
        if not update_data_path.exists():
            messagebox.showerror("Error", f"The update output file does not exist: {update_data_path}")
            return

        if not self.chart_to_update_path.get():
            messagebox.showerror("Error", "You must select the chart file to update.")
            return
        chart_to_update_path = Path(self.chart_to_update_path.get())
        if not chart_to_update_path.exists():
            messagebox.showerror("Error", f"The chart file to update does not exist: {chart_to_update_path}")
            return

        if not self.updated_chart_output_path.get():
            messagebox.showerror("Error", "You must provide the updated chart file path.")
            return
        updated_chart_output_path = Path(self.updated_chart_output_path.get())

        if chart_to_update_path.resolve() == updated_chart_output_path.resolve():
            messagebox.showerror(
                "Error",
                "The updated chart file must have a different path/name than the chart file to update.",
            )
            return

        self.set_running(True)
        self.log("Updating chart file data...\n")

        def worker():
            try:
                update_chart_data(chart_to_update_path, update_data_path, updated_chart_output_path, self.log)
                messagebox.showinfo("Success", "Chart file updated successfully.")
            except Exception:
                self.log("\nERROR:\n")
                self.log(traceback.format_exc())
                messagebox.showerror("Error", "An error occurred while updating the chart file.")
            finally:
                self.set_running(False)

        threading.Thread(target=worker, daemon=True).start()

    def open_chart_settings(self):
        dialog = tk.Toplevel(self)
        dialog.title("Chart settings")
        dialog.resizable(False, False)
        dialog.transient(self)
        dialog.grab_set()

        frame = ttk.Frame(dialog, padding=10)
        frame.pack(fill="both", expand=True)

        # Temporary working values: only applied to self.* if Save is pressed.
        initial_day = tk.StringVar(value=self.initial_day.get())
        initial_month = tk.StringVar(value=self.initial_month.get())
        initial_year = tk.StringVar(value=self.initial_year.get())
        min_day = tk.StringVar(value=self.x_min_day.get())
        min_month = tk.StringVar(value=self.x_min_month.get())
        min_year = tk.StringVar(value=self.x_min_year.get())
        max_day = tk.StringVar(value=self.x_max_day.get())
        max_month = tk.StringVar(value=self.x_max_month.get())
        max_year = tk.StringVar(value=self.x_max_year.get())
        major_unit = tk.StringVar(value=self.x_major_unit.get())
        y_axis_label = tk.StringVar(value=self.y_axis_label.get())
        y_axis_label_size = tk.StringVar(value=self.y_axis_label_size.get())
        x_axis_number_size = tk.StringVar(value=self.x_axis_number_size.get())
        y_axis_number_size = tk.StringVar(value=self.y_axis_number_size.get())
        chart_title_size = tk.StringVar(value=self.chart_title_size.get())
        legend_size = tk.StringVar(value=self.legend_size.get())

        initial_date_frame = ttk.LabelFrame(frame, text="Initial date", padding=10)
        initial_date_frame.grid(row=0, column=0, sticky="we", pady=5)
        self._date_fields(initial_date_frame, initial_day, initial_month, initial_year)

        min_frame = ttk.LabelFrame(frame, text="X axis minimum limit (date)", padding=10)
        min_frame.grid(row=1, column=0, sticky="we", pady=5)
        self._date_fields(min_frame, min_day, min_month, min_year)

        max_frame = ttk.LabelFrame(frame, text="X axis maximum limit (date)", padding=10)
        max_frame.grid(row=2, column=0, sticky="we", pady=5)
        self._date_fields(max_frame, max_day, max_month, max_year)

        unit_frame = ttk.LabelFrame(frame, text="Major unit (days)", padding=10)
        unit_frame.grid(row=3, column=0, sticky="we", pady=5)
        ttk.Label(unit_frame, text="Major unit").grid(row=0, column=0, sticky="w", padx=5, pady=4)
        ttk.Entry(unit_frame, textvariable=major_unit, width=10).grid(row=0, column=1, padx=5, pady=4)
        ttk.Label(unit_frame, text="(365.25 = 1 year)").grid(row=0, column=2, sticky="w", padx=5, pady=4)

        text_frame = ttk.LabelFrame(frame, text="Text and font sizes", padding=10)
        text_frame.grid(row=4, column=0, sticky="we", pady=5)

        ttk.Label(text_frame, text="Y axis label").grid(row=0, column=0, sticky="w", padx=5, pady=4)
        ttk.Entry(text_frame, textvariable=y_axis_label, width=40).grid(row=0, column=1, columnspan=3, sticky="we", padx=5, pady=4)

        ttk.Label(text_frame, text="Y axis label size").grid(row=1, column=0, sticky="w", padx=5, pady=4)
        ttk.Entry(text_frame, textvariable=y_axis_label_size, width=10).grid(row=1, column=1, padx=5, pady=4)

        ttk.Label(text_frame, text="Chart title size").grid(row=1, column=2, sticky="w", padx=5, pady=4)
        ttk.Entry(text_frame, textvariable=chart_title_size, width=10).grid(row=1, column=3, padx=5, pady=4)

        ttk.Label(text_frame, text="X axis number size").grid(row=2, column=0, sticky="w", padx=5, pady=4)
        ttk.Entry(text_frame, textvariable=x_axis_number_size, width=10).grid(row=2, column=1, padx=5, pady=4)

        ttk.Label(text_frame, text="Y axis number size").grid(row=2, column=2, sticky="w", padx=5, pady=4)
        ttk.Entry(text_frame, textvariable=y_axis_number_size, width=10).grid(row=2, column=3, padx=5, pady=4)

        ttk.Label(text_frame, text="Legend size").grid(row=3, column=0, sticky="w", padx=5, pady=4)
        ttk.Entry(text_frame, textvariable=legend_size, width=10).grid(row=3, column=1, padx=5, pady=4)

        buttons_frame = ttk.Frame(frame)
        buttons_frame.grid(row=5, column=0, sticky="e", pady=(10, 0))

        def on_save():
            try:
                datetime(int(initial_year.get()), int(initial_month.get()), int(initial_day.get()))
            except ValueError:
                messagebox.showerror("Error", "Invalid initial date. Use a valid day, month and year.", parent=dialog)
                return

            try:
                datetime(int(min_year.get()), int(min_month.get()), int(min_day.get()))
                datetime(int(max_year.get()), int(max_month.get()), int(max_day.get()))
            except ValueError:
                messagebox.showerror("Error", "Invalid X axis dates. Use a valid day, month and year.", parent=dialog)
                return

            try:
                unit_value = float(major_unit.get())
                if unit_value <= 0:
                    raise ValueError
            except ValueError:
                messagebox.showerror("Error", "The major unit must be a number greater than 0.", parent=dialog)
                return

            if not y_axis_label.get().strip():
                messagebox.showerror("Error", "The Y axis label cannot be empty.", parent=dialog)
                return

            size_fields = {
                "Y axis label size": y_axis_label_size,
                "Chart title size": chart_title_size,
                "X axis number size": x_axis_number_size,
                "Y axis number size": y_axis_number_size,
                "Legend size": legend_size,
            }
            for field_name, var in size_fields.items():
                try:
                    value = int(var.get())
                    if value <= 0:
                        raise ValueError
                except ValueError:
                    messagebox.showerror("Error", f"{field_name} must be an integer greater than 0.", parent=dialog)
                    return

            self.x_min_day.set(min_day.get())
            self.x_min_month.set(min_month.get())
            self.x_min_year.set(min_year.get())
            self.x_max_day.set(max_day.get())
            self.x_max_month.set(max_month.get())
            self.x_max_year.set(max_year.get())
            self.x_major_unit.set(major_unit.get())
            self.y_axis_label.set(y_axis_label.get())
            self.y_axis_label_size.set(y_axis_label_size.get())
            self.x_axis_number_size.set(x_axis_number_size.get())
            self.y_axis_number_size.set(y_axis_number_size.get())
            self.chart_title_size.set(chart_title_size.get())
            self.legend_size.set(legend_size.get())
            self.initial_day.set(initial_day.get())
            self.initial_month.set(initial_month.get())
            self.initial_year.set(initial_year.get())
            dialog.destroy()

        ttk.Button(buttons_frame, text="Save", command=on_save).pack(side="left", padx=5)
        ttk.Button(buttons_frame, text="Cancel", command=dialog.destroy).pack(side="left", padx=5)

    def _date_fields(self, parent, day_var, month_var, year_var):
        ttk.Label(parent, text="Day").grid(row=0, column=0, sticky="w", padx=5, pady=4)
        ttk.Entry(parent, textvariable=day_var, width=8).grid(row=0, column=1, padx=5, pady=4)

        ttk.Label(parent, text="Month").grid(row=0, column=2, sticky="w", padx=5, pady=4)
        ttk.Entry(parent, textvariable=month_var, width=8).grid(row=0, column=3, padx=5, pady=4)

        ttk.Label(parent, text="Year").grid(row=0, column=4, sticky="w", padx=5, pady=4)
        ttk.Entry(parent, textvariable=year_var, width=10).grid(row=0, column=5, padx=5, pady=4)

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
            "chart_to_update_path": self.chart_to_update_path,
            "updated_chart_output_path": self.updated_chart_output_path,
            "initial_day": self.initial_day,
            "initial_month": self.initial_month,
            "initial_year": self.initial_year,
            "use_piezo_info_file": self.use_piezo_info_file,
            "only_update_file": self.only_update_file,
            "plot_sensor_elevation": self.plot_sensor_elevation,
            "split_zones": self.split_zones,
            "plot_obs": self.plot_obs,
            "x_min_day": self.x_min_day,
            "x_min_month": self.x_min_month,
            "x_min_year": self.x_min_year,
            "x_max_day": self.x_max_day,
            "x_max_month": self.x_max_month,
            "x_max_year": self.x_max_year,
            "x_major_unit": self.x_major_unit,
            "y_axis_label": self.y_axis_label,
            "y_axis_label_size": self.y_axis_label_size,
            "x_axis_number_size": self.x_axis_number_size,
            "y_axis_number_size": self.y_axis_number_size,
            "chart_title_size": self.chart_title_size,
            "legend_size": self.legend_size,
        }

    def save_settings(self):
        data = {name: var.get() for name, var in self._settings_vars().items()}
        try:
            SETTINGS_FILE.write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")
        except OSError:
            pass  # do not block execution/close if it cannot be saved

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
            raise ValueError("You must select the target file.")

        if self.use_piezo_info_file.get() and not self.piezo_info_path.get():
            raise ValueError("You must select the piezo info file.")

        if self.only_update_file.get() and not self.update_path.get():
            raise ValueError("You must select the update output.")

        if not self.only_update_file.get() and not self.plot_output_path.get():
            raise ValueError("You must select the chart output.")

        try:
            initial_date = datetime(
                int(self.initial_year.get()),
                int(self.initial_month.get()),
                int(self.initial_day.get()),
            )
        except ValueError:
            raise ValueError("Invalid initial date. Use a valid day, month and year.")

        try:
            x_min_date = datetime(
                int(self.x_min_year.get()),
                int(self.x_min_month.get()),
                int(self.x_min_day.get()),
            )
            x_max_date = datetime(
                int(self.x_max_year.get()),
                int(self.x_max_month.get()),
                int(self.x_max_day.get()),
            )
        except ValueError:
            raise ValueError("Invalid X axis date limits. Check them in Chart settings.")

        if x_max_date <= x_min_date:
            raise ValueError("The X axis maximum limit must be later than the minimum limit.")

        try:
            x_major_unit = float(self.x_major_unit.get())
            if x_major_unit <= 0:
                raise ValueError
        except ValueError:
            raise ValueError("The X axis major unit must be a number greater than 0.")

        if not self.y_axis_label.get().strip():
            raise ValueError("The Y axis label cannot be empty.")

        size_fields = {
            "Y axis label size": self.y_axis_label_size,
            "Chart title size": self.chart_title_size,
            "X axis number size": self.x_axis_number_size,
            "Y axis number size": self.y_axis_number_size,
            "Legend size": self.legend_size,
        }
        parsed_sizes = {}
        for field_name, var in size_fields.items():
            try:
                value = int(var.get())
                if value <= 0:
                    raise ValueError
            except ValueError:
                raise ValueError(f"{field_name} must be an integer greater than 0. Check it in Chart settings.")
            parsed_sizes[field_name] = value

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
            "chart_title_size": parsed_sizes["Chart title size"],
            "chart_title_bold": True,
            "scale_y_axis": True,
            "scale_y_axis_min_ajust": 200,
            "scale_y_axis_max_ajust": 200,
            "y_title": self.y_axis_label.get(),
            "y_title_font": "Arial",
            "y_title_size": parsed_sizes["Y axis label size"],
            "y_title_bold": True,
            "y_label_font": "Arial",
            "y_label_size": parsed_sizes["Y axis number size"],
            "x_max": to_excel(x_max_date),
            "x_min": to_excel(x_min_date),
            "x_mayor_unit": x_major_unit,
            "x_time_unit": "days",
            "x_label_format": "yyyy",
            "x_title_font": "Arial",
            "x_title_size": parsed_sizes["X axis number size"],
            "legend_pos": "b",
            "legend_font": "Arial",
            "legend_bold": False,
            "legend_size": parsed_sizes["Legend size"],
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
        self.log("Starting...\n")

        def worker():
            try:
                main_process(config, self.log)
                messagebox.showinfo("Success", "Process completed successfully.")
            except Exception:
                self.log("\nERROR:\n")
                self.log(traceback.format_exc())
                messagebox.showerror("Error", "An error occurred during execution.")
            finally:
                self.set_running(False)

        threading.Thread(target=worker, daemon=True).start()


if __name__ == "__main__":
    app = PostprocessorGUI()
    app.mainloop()