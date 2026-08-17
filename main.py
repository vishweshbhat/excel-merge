import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pandas as pd
import os

from openpyxl import load_workbook
from openpyxl.styles import (
    Font,
    PatternFill,
    Border,
    Side,
    Alignment
)
from openpyxl.worksheet.table import (
    Table,
    TableStyleInfo
)


class ExcelMergerApp:

    def __init__(self, root):

        self.root = root
        self.root.title("Business Lead Merger")
        self.root.geometry("800x550")

        self.file_paths = []

        self.create_widgets()

    def create_widgets(self):

        title = tk.Label(
            self.root,
            text="Business Lead Merger & Formatter",
            font=("Arial", 16, "bold")
        )
        title.pack(pady=10)

        file_frame = tk.Frame(self.root)
        file_frame.pack(fill=tk.BOTH, expand=True, padx=10)

        add_btn = tk.Button(
            file_frame,
            text="Add Excel Files",
            command=self.add_files,
            bg="#4CAF50",
            fg="white"
        )
        add_btn.pack(pady=5)

        scrollbar = tk.Scrollbar(file_frame)

        self.files_listbox = tk.Listbox(
            file_frame,
            height=12,
            yscrollcommand=scrollbar.set
        )

        scrollbar.config(command=self.files_listbox.yview)

        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.files_listbox.pack(fill=tk.BOTH, expand=True)

        remove_btn = tk.Button(
            file_frame,
            text="Remove Selected",
            command=self.remove_selected
        )
        remove_btn.pack(pady=5)

        output_frame = tk.Frame(self.root)
        output_frame.pack(fill=tk.X, padx=10, pady=10)

        tk.Label(
            output_frame,
            text="Output File:"
        ).grid(row=0, column=0, sticky="w")

        self.output_path_var = tk.StringVar()

        output_entry = tk.Entry(
            output_frame,
            textvariable=self.output_path_var,
            width=60
        )
        output_entry.grid(row=0, column=1, padx=5)

        browse_btn = tk.Button(
            output_frame,
            text="Browse",
            command=self.browse_output
        )
        browse_btn.grid(row=0, column=2)

        process_btn = tk.Button(
            self.root,
            text="Merge & Beautify",
            command=self.process_files,
            bg="#2196F3",
            fg="white",
            font=("Arial", 12, "bold")
        )

        process_btn.pack(pady=10)

        self.progress = ttk.Progressbar(
            self.root,
            orient="horizontal",
            mode="determinate",
            length=600
        )

        self.progress.pack(pady=10)

        self.status_var = tk.StringVar()
        self.status_var.set("Ready")

        tk.Label(
            self.root,
            textvariable=self.status_var
        ).pack()

    def add_files(self):

        files = filedialog.askopenfilenames(
            title="Select Excel Files",
            filetypes=[
                ("Excel Files", "*.xlsx *.xls")
            ]
        )

        for file in files:

            if file not in self.file_paths:

                self.file_paths.append(file)

                self.files_listbox.insert(
                    tk.END,
                    os.path.basename(file)
                )

    def remove_selected(self):

        selected = self.files_listbox.curselection()

        for index in reversed(selected):

            self.files_listbox.delete(index)
            del self.file_paths[index]

    def browse_output(self):

        filename = filedialog.asksaveasfilename(
            title="Save Output File",
            defaultextension=".xlsx",
            filetypes=[
                ("Excel Files", "*.xlsx")
            ]
        )

        if filename:
            self.output_path_var.set(filename)

    def beautify_excel(self, filepath):

        wb = load_workbook(filepath)

        ws = wb["Businesses"]

        header_fill = PatternFill(
            "solid",
            fgColor="1F4E78"
        )

        header_font = Font(
            color="FFFFFF",
            bold=True,
            size=11
        )

        red_fill = PatternFill(
            "solid",
            fgColor="FFC7CE"
        )

        green_fill = PatternFill(
            "solid",
            fgColor="C6EFCE"
        )

        thin_border = Border(
            left=Side(style="thin"),
            right=Side(style="thin"),
            top=Side(style="thin"),
            bottom=Side(style="thin")
        )

        for cell in ws[1]:

            cell.fill = header_fill
            cell.font = header_font

        ws.freeze_panes = "A2"

        has_website_col = None

        for cell in ws[1]:

            if str(cell.value).strip().lower() == "has website":
                has_website_col = cell.column
                break

        for row in ws.iter_rows():

            for cell in row:

                cell.border = thin_border

                cell.alignment = Alignment(
                    vertical="center"
                )

        if has_website_col:

            for row_num in range(
                2,
                ws.max_row + 1
            ):

                value = ws.cell(
                    row=row_num,
                    column=has_website_col
                ).value

                value = str(value).strip().lower()

                fill = (
                    red_fill
                    if value == "no"
                    else green_fill
                )

                for col_num in range(
                    1,
                    ws.max_column + 1
                ):

                    ws.cell(
                        row=row_num,
                        column=col_num
                    ).fill = fill

        for column in ws.columns:

            max_length = 0

            letter = column[0].column_letter

            for cell in column:

                try:

                    if cell.value:

                        max_length = max(
                            max_length,
                            len(str(cell.value))
                        )

                except:
                    pass

            ws.column_dimensions[
                letter
            ].width = min(
                max_length + 4,
                70
            )

        table = Table(
            displayName="BusinessLeads",
            ref=ws.dimensions
        )

        style = TableStyleInfo(
            name="TableStyleMedium9",
            showRowStripes=True,
            showColumnStripes=False
        )

        table.tableStyleInfo = style

        ws.add_table(table)

        summary = wb["Summary"]

        for cell in summary[1]:

            cell.fill = header_fill
            cell.font = header_font

        wb.save(filepath)

    def process_files(self):

        try:

            if not self.file_paths:

                messagebox.showerror(
                    "Error",
                    "Please select files."
                )
                return

            if not self.output_path_var.get():

                messagebox.showerror(
                    "Error",
                    "Please select output file."
                )
                return

            all_data = []

            total = len(self.file_paths)

            for i, file_path in enumerate(self.file_paths):

                self.progress["value"] = (
                    (i + 1) / total
                ) * 50

                self.status_var.set(
                    f"Reading {os.path.basename(file_path)}"
                )

                self.root.update()

                try:

                    df = pd.read_excel(
                        file_path,
                        skiprows=5
                    )

                    df = df.dropna(
                        how="all"
                    )

                    df.columns = [
                        str(col).strip()
                        for col in df.columns
                    ]

                    all_data.append(df)

                except Exception as e:

                    print(
                        f"Skipped {file_path}: {e}"
                    )

            if not all_data:

                raise Exception(
                    "No valid data found."
                )

            combined = pd.concat(
                all_data,
                ignore_index=True
            )

            combined["Phone"] = (
                combined["Phone"]
                .fillna("")
                .astype(str)
                .str.replace(
                    r"\D",
                    "",
                    regex=True
                )
            )

            combined = combined.drop_duplicates(
                subset=["Phone"],
                keep="first"
            )

            combined = combined.sort_values(
                by="Has Website",
                ascending=True
            )

            output_file = self.output_path_var.get()

            with pd.ExcelWriter(
                output_file,
                engine="openpyxl"
            ) as writer:

                combined.to_excel(
                    writer,
                    sheet_name="Businesses",
                    index=False
                )

                total_businesses = len(combined)

                with_website = len(
                    combined[
                        combined["Has Website"]
                        .astype(str)
                        .str.lower()
                        == "yes"
                    ]
                )

                without_website = len(
                    combined[
                        combined["Has Website"]
                        .astype(str)
                        .str.lower()
                        == "no"
                    ]
                )

                summary = pd.DataFrame(
                    {
                        "Metric": [
                            "Total Businesses",
                            "Businesses With Website",
                            "Businesses Without Website",
                            "Cold Call Targets %"
                        ],
                        "Value": [
                            total_businesses,
                            with_website,
                            without_website,
                            round(
                                (
                                    without_website
                                    / total_businesses
                                ) * 100,
                                2
                            )
                            if total_businesses
                            else 0
                        ]
                    }
                )

                summary.to_excel(
                    writer,
                    sheet_name="Summary",
                    index=False
                )

            self.status_var.set(
                "Formatting workbook..."
            )

            self.beautify_excel(
                output_file
            )

            self.progress["value"] = 100

            self.status_var.set(
                "Completed Successfully"
            )

            messagebox.showinfo(
                "Success",
                f"Done!\n\n"
                f"Businesses: {len(combined)}"
            )

        except Exception as e:

            messagebox.showerror(
                "Error",
                str(e)
            )

            self.status_var.set(
                "Failed"
            )


if __name__ == "__main__":

    root = tk.Tk()

    app = ExcelMergerApp(root)

    root.mainloop()