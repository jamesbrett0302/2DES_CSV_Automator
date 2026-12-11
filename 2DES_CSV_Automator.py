import csv
import json
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox
from openpyxl import load_workbook

OVER_VALUE = 1000000
SETTINGS_FILE = Path("tecan_export_settings.json")


def load_settings():
    if SETTINGS_FILE.exists():
        try:
            with open(SETTINGS_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return {}


def save_settings(settings):
    with open(SETTINGS_FILE, "w", encoding="utf-8") as f:
        json.dump(settings, f, indent=2)


def pick_file(title, filetypes, initial_dir=""):
    root = tk.Tk()
    root.withdraw()
    path = filedialog.askopenfilename(title=title, filetypes=filetypes, initialdir=initial_dir)
    root.destroy()
    return path


def pick_folder(title, initial_dir=""):
    root = tk.Tk()
    root.withdraw()
    path = filedialog.askdirectory(title=title, initialdir=initial_dir)
    root.destroy()
    return path


def clean_value(value):
    if value == "OVER":
        return OVER_VALUE
    if value is None:
        return ""
    if isinstance(value, (int, float)):
        return 0 if value < 0 else value
    try:
        num = float(value)
        return 0 if num < 0 else num
    except Exception:
        return value


def get_plate_name(plate_sheet, well_id):
    try:
        value = plate_sheet[well_id].value
    except Exception:
        return well_id

    if value is None:
        return well_id

    value = str(value).strip()
    return value if value else well_id


def choose_sheet_name(sheetnames, prompt, default_name):
    root = tk.Tk()
    root.title("Sheet Selection")
    root.geometry("500x320")

    tk.Label(root, text=prompt, font=("Arial", 11, "bold")).pack(pady=(10, 5))
    tk.Label(root, text="Available sheets:").pack()

    listbox = tk.Listbox(root, height=min(len(sheetnames), 10), width=40)
    for name in sheetnames:
        listbox.insert(tk.END, name)
    listbox.pack(pady=5)

    if default_name in sheetnames:
        idx = sheetnames.index(default_name)
        listbox.selection_set(idx)
        listbox.see(idx)

    selected = {"value": None}

    def confirm():
        selection = listbox.curselection()
        if not selection:
            messagebox.showerror("No selection", "Please select a worksheet.", parent=root)
            return
        selected["value"] = sheetnames[selection[0]]
        root.destroy()

    def cancel():
        root.destroy()

    button_frame = tk.Frame(root)
    button_frame.pack(pady=10)

    tk.Button(button_frame, text="OK", width=12, command=confirm).pack(side=tk.LEFT, padx=5)
    tk.Button(button_frame, text="Cancel", width=12, command=cancel).pack(side=tk.LEFT, padx=5)

    root.mainloop()

    if selected["value"] is None:
        raise SystemExit("Cancelled by user.")

    return selected["value"]


def ask_variables(settings):
    root = tk.Tk()
    root.title("Tecan Export Variables")
    root.geometry("520x420")

    entries = {}

    fields = [
        ("first_sample_row", "First sample row", settings.get("first_sample_row", 36)),
        ("last_sample_row", "Last sample row", settings.get("last_sample_row", 75)),
        ("first_sample_second_scan_row", "First sample, second scan row", settings.get("first_sample_second_scan_row", 105)),
        ("emission_point_count", "Emission point count", settings.get("emission_point_count", 115)),
        ("points_discarded_per_scan", "Points discarded per scan", settings.get("points_discarded_per_scan", 3)),
        ("first_excitation_row", "First excitation row", settings.get("first_excitation_row", 21)),
        ("last_excitation_row", "Last excitation row", settings.get("last_excitation_row", 2643)),
        ("emission_row", "Emission wavelength row", settings.get("emission_row", 35)),
    ]

    tk.Label(
        root,
        text="Enter export settings",
        font=("Arial", 12, "bold")
    ).grid(row=0, column=0, columnspan=2, pady=(10, 15))

    for i, (key, label, default) in enumerate(fields, start=1):
        tk.Label(root, text=label, anchor="w", width=28).grid(row=i, column=0, padx=10, pady=5, sticky="w")
        entry = tk.Entry(root, width=20)
        entry.insert(0, str(default))
        entry.grid(row=i, column=1, padx=10, pady=5, sticky="w")
        entries[key] = entry

    result = {"values": None}

    def submit():
        values = {}
        try:
            for key in entries:
                values[key] = int(entries[key].get().strip())

            if values["first_sample_second_scan_row"] <= values["first_sample_row"]:
                raise ValueError("First sample, second scan row must be greater than first sample row.")

            result["values"] = values
            root.destroy()
        except ValueError as e:
            messagebox.showerror("Invalid input", str(e), parent=root)

    def cancel():
        root.destroy()

    button_frame = tk.Frame(root)
    button_frame.grid(row=len(fields) + 1, column=0, columnspan=2, pady=20)

    tk.Button(button_frame, text="OK", width=12, command=submit).pack(side=tk.LEFT, padx=5)
    tk.Button(button_frame, text="Cancel", width=12, command=cancel).pack(side=tk.LEFT, padx=5)

    root.mainloop()

    if result["values"] is None:
        raise SystemExit("Cancelled by user.")

    return result["values"]


def main():
    settings = load_settings()

    last_excel_dir = settings.get("last_excel_dir", "")
    last_output_dir = settings.get("last_output_dir", "")

    excel_path = pick_file(
        "Select the Tecan Excel file",
        [("Excel files", "*.xlsx *.xlsm")],
        initial_dir=last_excel_dir
    )
    if not excel_path:
        raise SystemExit("No Excel file selected.")

    output_folder = pick_folder(
        "Select the output folder for CSV files",
        initial_dir=last_output_dir
    )
    if not output_folder:
        raise SystemExit("No output folder selected.")

    values = ask_variables(settings)

    first_sample_row = values["first_sample_row"]
    last_sample_row = values["last_sample_row"]
    first_sample_second_scan_row = values["first_sample_second_scan_row"]
    rows_per_scan = first_sample_second_scan_row - first_sample_row
    emission_point_count = values["emission_point_count"]
    points_discarded_per_scan = values["points_discarded_per_scan"]
    first_excitation_row = values["first_excitation_row"]
    last_excitation_row = values["last_excitation_row"]
    emission_row = values["emission_row"]

    number_of_scans = ((last_excitation_row - first_excitation_row) // rows_per_scan) + 1

    wb = load_workbook(excel_path, data_only=True)

    print("Workbook sheets:", wb.sheetnames)
    if len(wb.sheetnames) < 2:
        raise SystemExit("Workbook does not contain at least two worksheets.")

    default_plate_sheet = settings.get("plate_sheet_name", wb.sheetnames[0])
    default_raw_sheet = settings.get("raw_sheet_name", wb.sheetnames[1] if len(wb.sheetnames) > 1 else wb.sheetnames[0])

    plate_sheet_name = choose_sheet_name(wb.sheetnames, "Select the plate map sheet", default_plate_sheet)
    raw_sheet_name = choose_sheet_name(wb.sheetnames, "Select the raw data sheet", default_raw_sheet)

    plate_sheet = wb[plate_sheet_name]
    raw_sheet = wb[raw_sheet_name]

    print("Using plate map sheet:", plate_sheet.title)
    print("Using raw data sheet:", raw_sheet.title)
    print("First sample row:", first_sample_row)
    print("Last sample row:", last_sample_row)
    print("First sample, second scan row:", first_sample_second_scan_row)
    print("Calculated rows per scan:", rows_per_scan)
    print("Emission point count:", emission_point_count)
    print("Points discarded per scan:", points_discarded_per_scan)
    print("First excitation row:", first_excitation_row)
    print("Last excitation row:", last_excitation_row)
    print("Emission wavelength row:", emission_row)
    print("Calculated number of scans:", number_of_scans)
    print("Output folder:", output_folder)

    emission_wavelengths = []
    for col in range(2, 2 + emission_point_count):
        emission_wavelengths.append(raw_sheet.cell(row=emission_row, column=col).value)

    excitation_wavelengths = []
    for scan_index in range(number_of_scans):
        excitation_row = first_excitation_row + scan_index * rows_per_scan
        excitation_wavelengths.append(raw_sheet.cell(row=excitation_row, column=5).value)

    output_folder = Path(output_folder)
    files_written = 0

    for sample_row in range(first_sample_row, last_sample_row + 1):
        well_id = raw_sheet.cell(row=sample_row, column=1).value
        print(f"Row {sample_row}, col A raw value: {well_id!r}")

        if well_id is None:
            print(f"Skipping row {sample_row}: empty well id")
            continue

        well_id = str(well_id).strip()
        if not well_id:
            print(f"Skipping row {sample_row}: blank well id after strip")
            continue

        sample_name = get_plate_name(plate_sheet, well_id)
        output_path = output_folder / f"{sample_name}.csv"
        print(f"About to save: {output_path}")

        matrix_columns = []
        for scan_index in range(number_of_scans):
            current_row = sample_row + scan_index * rows_per_scan
            current_points_to_read = emission_point_count - scan_index * points_discarded_per_scan

            if current_points_to_read <= 0:
                print(f"Stopping scans for row {sample_row}: no points left to read")
                break

            column_values = []
            for col in range(2, 2 + current_points_to_read):
                raw_value = raw_sheet.cell(row=current_row, column=col).value
                column_values.append(clean_value(raw_value))

            matrix_columns.append(column_values)

        if not matrix_columns:
            print(f"Skipping row {sample_row}: no scan data collected")
            continue

        table = []

        header_row = [""]
        for value in excitation_wavelengths[:len(matrix_columns)]:
            header_row.append(value)
        table.append(header_row)

        for i in range(emission_point_count):
            row = [emission_wavelengths[i] if i < len(emission_wavelengths) else ""]
            for scan_index, column_values in enumerate(matrix_columns):
                if i < scan_index * points_discarded_per_scan:
                    row.append("")
                else:
                    shifted_index = i - scan_index * points_discarded_per_scan
                    if 0 <= shifted_index < len(column_values):
                        row.append(column_values[shifted_index])
                    else:
                        row.append("")
            table.append(row)

        with open(output_path, "w", newline="", encoding="utf-8") as f:
            writer = csv.writer(f)
            writer.writerows(table)

        files_written += 1
        print(f"Saved: {output_path.name}")

    settings["last_excel_dir"] = str(Path(excel_path).parent)
    settings["last_output_dir"] = str(Path(output_folder))
    settings["first_sample_row"] = first_sample_row
    settings["last_sample_row"] = last_sample_row
    settings["first_sample_second_scan_row"] = first_sample_second_scan_row
    settings["rows_per_scan"] = rows_per_scan
    settings["emission_point_count"] = emission_point_count
    settings["points_discarded_per_scan"] = points_discarded_per_scan
    settings["first_excitation_row"] = first_excitation_row
    settings["last_excitation_row"] = last_excitation_row
    settings["emission_row"] = emission_row
    settings["plate_sheet_name"] = plate_sheet_name
    settings["raw_sheet_name"] = raw_sheet_name
    save_settings(settings)

    print(f"Done. Files written: {files_written}")

    root = tk.Tk()
    root.withdraw()
    if files_written == 0:
        messagebox.showwarning(
            "No files written",
            "CSV export completed, but zero files were written.\n\n"
            "Check the console output for:\n"
            "- workbook sheet names\n"
            "- selected plate/raw sheets\n"
            "- the values in column A of your sample rows",
            parent=root
        )
    else:
        messagebox.showinfo("Complete", f"CSV export complete.\nFiles written: {files_written}", parent=root)
    root.destroy()


if __name__ == "__main__":
    main()