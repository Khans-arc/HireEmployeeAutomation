import os
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font
from tkinter import Tk, Button, Label, filedialog, messagebox
import json

with open("allowed_headers.json", "r") as file:
    allowed_headers = json.load(file)

POSSIBLE_ID_COLUMNS = [
    "KIM ID",
    "Employee ID",
    "Employee_ID",
    "ID",
    "Worker ID",
    "Employee Number"
]


def normalize_header(value):
    if value is None:
        return ""
    return str(value).strip()


def is_green_like(cell):
    """
    Detects whether a cell fill is green-like.
    It checks if the green RGB channel is stronger than red and blue.
    """

    fill = cell.fill

    if fill is None:
        return False

    color = fill.fgColor

    if color is None:
        return False

    # Only handles direct RGB fills
    rgb = color.rgb

    if rgb is None:
        return False

    rgb = str(rgb).upper()

    # Remove alpha channel if present, e.g. FF92D050 -> 92D050
    if len(rgb) == 8:
        rgb = rgb[2:]

    if len(rgb) != 6:
        return False

    try:
        red = int(rgb[0:2], 16)
        green = int(rgb[2:4], 16)
        blue = int(rgb[4:6], 16)
    except ValueError:
        return False

    # Green must be clearly dominant
    return green > red and green > blue and green >= 80


class EmployeeAutomationApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Hire Employee Automation")
        self.root.geometry("560x280")
        self.root.protocol("WM_DELETE_WINDOW", self.close_app)

        self.report_file = None
        self.workday_file = None
    
        Label(
            root,
            text="Hire Employee Automation",
            font=("Arial", 16, "bold")
        ).pack(pady=15)

        Button(
            root,
            text="Upload Hire Employee Report",
            command=self.upload_report,
            width=40
        ).pack(pady=8)

        Button(
            root,
            text="Upload Hire Employee Data / Workday File",
            command=self.upload_workday,
            width=40
        ).pack(pady=8)

        self.status_label = Label(root, text="No files selected", fg="gray")
        self.status_label.pack(pady=10)

        Button(
            root,
            text="PROCESS FILES",
            command=self.process_files,
            width=40,
            bg="green",
            fg="white"
        ).pack(pady=15)

    def close_app(self):
        self.root.quit()
        self.root.destroy()

    def upload_report(self):
        self.report_file = filedialog.askopenfilename(
            title="Select Hire Employee Report",
            filetypes=[("Excel Files", "*.xlsx")]
        )
        self.update_status()

    def upload_workday(self):
        self.workday_file = filedialog.askopenfilename(
            title="Select Hire Employee Data / Workday File",
            filetypes=[("Excel Files", "*.xlsx")]
        )
        self.update_status()

    def update_status(self):
        report_status = "Report selected" if self.report_file else "Report missing"
        workday_status = "Workday selected" if self.workday_file else "Workday missing"
        self.status_label.config(text=f"{report_status} | {workday_status}")

    def process_files(self):
        if not self.report_file or not self.workday_file:
            messagebox.showerror("Missing files", "Upload both Excel files first.")
            return

        try:
            output_path, summary = self.run_automation()
            messagebox.showinfo(
                "Success",
                f"File processed successfully.\n\nSaved here:\n{output_path}\n\n{summary}"
            )
        except Exception as e:
            messagebox.showerror("Error", str(e))

    def detect_id_column_in_dataframe(self, df):
        for col in df.columns:
            if normalize_header(col) in POSSIBLE_ID_COLUMNS:
                return col
        raise ValueError(
            "No employee ID column found in Hire Employee Report. "
            "Expected one of: " + ", ".join(POSSIBLE_ID_COLUMNS)
        )

    def detect_id_column_in_workday(self, ws, header_row):
        for cell in ws[header_row]:
            header = normalize_header(cell.value)
            if header in POSSIBLE_ID_COLUMNS:
                return cell.column
        raise ValueError(
            "No employee ID column found in Workday file. "
            "Expected one of: " + ", ".join(POSSIBLE_ID_COLUMNS)
        )

    def run_automation(self):
        # =========================
        # 1. Read report/master file
        # =========================
        report_df = pd.read_excel(self.report_file)
        report_df.columns = [normalize_header(col) for col in report_df.columns]

        id_column = self.detect_id_column_in_dataframe(report_df)

        report_df[id_column] = report_df[id_column].astype(str).str.strip()

        # Remove empty IDs
        report_df = report_df[report_df[id_column].notna()]
        report_df = report_df[report_df[id_column] != ""]

        # Check duplicate IDs
        duplicate_ids = report_df[report_df.duplicated(subset=[id_column], keep=False)][id_column].unique()

        if len(duplicate_ids) > 0:
            raise ValueError(
                "Duplicate employee IDs found in Hire Employee Report:\n"
                + ", ".join(map(str, duplicate_ids[:20]))
            )

        report_lookup = report_df.set_index(id_column)

        # =========================
        # 2. Open Workday file
        # =========================
        wb = load_workbook(self.workday_file)
        ws = wb.active

        header_row = 1
        first_data_row = 2

        workday_id_col = self.detect_id_column_in_workday(ws, header_row)

        filled_cells = 0
        matched_employees = 0
        missing_employee_ids = []
        green_headers_found = []
        green_headers_missing_in_report = []

        # =========================
        # 3. Detect green headers
        # =========================
        fillable_columns = []

        for col in range(1, ws.max_column + 1):
            header_cell = ws.cell(row=header_row, column=col)
            header_name = normalize_header(header_cell.value)

            if not header_name:
                continue

            header_is_green = is_green_like(header_cell)
            header_exists_in_report = header_name in report_df.columns

            # TWO CONDITIONS:
            # 1. Header cell is green
            # 2. Header exists in report file
            if (
                header_is_green
                and header_exists_in_report
                and header_name in allowed_headers
            ):
                fillable_columns.append((col, header_name))
                green_headers_found.append(header_name)

            elif header_is_green and not header_exists_in_report:
                green_headers_missing_in_report.append(header_name)

        if not fillable_columns:
            raise ValueError(
                "No fillable green columns found.\n\n"
                "Possible reasons:\n"
                "1. The green color is not stored as a direct Excel fill color.\n"
                "2. Headers do not match between both files.\n"
                "3. Green cells are not in row 1."
            )

        # =========================
        # 4. Create Workday rows from Report file
        # =========================

        # Clear existing old data rows, if any
        for row in range(first_data_row, ws.max_row + 1):
            for col in range(1, ws.max_column + 1):
                ws.cell(row=row, column=col).value = None

        current_row = first_data_row

        for employee_id, employee_record in report_lookup.iterrows():
            # Write employee ID into Workday KIM ID column
            ws.cell(row=current_row, column=workday_id_col).value = employee_id

            matched_employees += 1

            # Fill only green + allowed + matching headers
            for col, header_name in fillable_columns:
                target_cell = ws.cell(row=current_row, column=col)
            
                value = employee_record[header_name]

                if pd.isna(value):
                    value = None

                target_cell.value = value

                # Force black font
                target_cell.font = Font(
                    name=target_cell.font.name,
                    size=target_cell.font.sz,
                    bold=target_cell.font.bold,
                    italic=target_cell.font.italic,
                    color="000000"
                )

            # Format date columns as Excel dates
                if "date" in header_name.lower() and pd.notna(value):
                    target_cell.number_format = "dd/mm/yyyy"

                filled_cells += 1

            current_row += 1

        # =========================
        # 5. Save output
        # =========================
        output_folder = "output_files"
        os.makedirs(output_folder, exist_ok=True)

        output_path = os.path.join(output_folder, "Hire employee data_completed.xlsx")
        wb.save(output_path)

        summary = (
            f"Matched employees: {matched_employees}\n"
            f"Filled cells: {filled_cells}\n"
            f"Green headers filled: {len(green_headers_found)}\n"
            f"Green headers missing in report: {len(green_headers_missing_in_report)}\n"
            f"Missing employee IDs: {len(missing_employee_ids)}"
        )

        return output_path, summary


if __name__ == "__main__":
    root = Tk()
    app = EmployeeAutomationApp(root)
    root.mainloop()