import pandas as pd
import os
import shutil
from openpyxl import load_workbook
from rich.console import Console
from rich.panel import Panel
from rich.prompt import Prompt
from rich.progress import Progress

def get_column_index_from_letter(letter):
    """Converts a column letter (e.g., 'A', 'B') to a 1-based column index."""
    index = 0
    for char in letter.upper():
        index = index * 26 + (ord(char) - ord('A') + 1)
    return index

def process_excel_data():
    """
    Reads an Excel file, processes a column with comma-separated values,
    and creates separate Excel files for each unique value, preserving the original styling.
    """
    console = Console()

    # --- UI Header ---
    console.print(Panel.fit("[bold magenta]Excel Processor[/bold magenta]", border_style="green"))
    console.print("This tool splits an Excel file into multiple files based on a column's values.\n")

    # --- User Input ---
    input_file_name = Prompt.ask("[bold]Enter the name of the input Excel file[/bold] (e.g., responses)")
    output_folder = Prompt.ask("[bold]Enter the name of the output folder[/bold]")
    column_letter = Prompt.ask("[bold]Enter the column letter to process[/bold] (e.g., B)")
    # ---------------------

    # Add .xlsx extension if not present
    if not input_file_name.lower().endswith('.xlsx'):
        input_file = f"{input_file_name}.xlsx"
    else:
        input_file = input_file_name

    try:
        # Read the Excel file with pandas to easily get data
        df = pd.read_excel(input_file)
        # Get column name from letter for pandas
        col_index_pd = get_column_index_from_letter(column_letter) - 1
        if col_index_pd < 0 or col_index_pd >= len(df.columns):
             raise ValueError(f"Invalid column letter: {column_letter}")
        column_name = df.columns[col_index_pd]

    except FileNotFoundError:
        console.print(f"[bold red]Error:[/bold red] The file '{input_file}' was not found.")
        return
    except ValueError as e:
        console.print(f"[bold red]Error:[/bold red] {e}")
        return

    # Create the output folder if it doesn't exist
    if not os.path.exists(output_folder):
        os.makedirs(output_folder)

    # Get all unique courses
    all_courses = set()
    df[column_name] = df[column_name].astype(str) # Ensure column is string type
    for courses_list in df[column_name].dropna():
        for course in courses_list.split(','):
            all_courses.add(course.strip())

    # For each course, create a styled Excel file
    with Progress() as progress:
        task = progress.add_task("[cyan]Processing courses...", total=len(all_courses))

        for course in all_courses:
            output_file = os.path.join(output_folder, f"{course}.xlsx")

            # 1. Copy the original file to preserve style
            shutil.copy(input_file, output_file)

            # 2. Open the new file with openpyxl to modify it
            workbook = load_workbook(output_file)
            sheet = workbook.active

            # 3. Determine which rows to delete
            rows_to_delete = []
            col_idx = get_column_index_from_letter(column_letter)

            # Iterate over rows (starting from 2 to skip header)
            for row_num in range(2, sheet.max_row + 1):
                cell_value = sheet.cell(row=row_num, column=col_idx).value
                # Check if the course is NOT in the cell's value
                if not cell_value or course not in str(cell_value):
                    rows_to_delete.append(row_num)

            # 4. Delete rows from the bottom up to avoid index shifting issues
            for row_num in reversed(rows_to_delete):
                sheet.delete_rows(row_num, 1)

            # 5. Update the course column in the remaining rows
            for row_num in range(2, sheet.max_row + 1):
                sheet.cell(row=row_num, column=col_idx).value = course

            # 6. Save the modified workbook
            workbook.save(output_file)
            progress.update(task, advance=1)
            console.print(f"[green]✔[/green] Created '{output_file}' for course '{course}'.")

    console.print(f"\n[bold green]All files have been processed successfully![/bold green]")

if __name__ == "__main__":
    process_excel_data()
