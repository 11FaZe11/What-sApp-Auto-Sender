import pywhatkit
import time
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string
import pyautogui
import os

def display_menu():
    """Clears the screen and displays the main menu."""
    os.system('cls' if os.name == 'nt' else 'clear')
    print("=====================================")
    print("  WhatsApp Messenger FAZEEE           ")
    print("=====================================")
    print("1. Send Messages from Excel File")
    print("2. Exit")
    print("-------------------------------------")

def send_messages_flow():
    """Handles the entire process of getting user input, reading the sheet, and sending messages."""
    try:
        # Ask the user for the Excel filename (without extension)
        file_base = input("Enter Excel filename (without extension, e.g. p1): ").strip()
        if not file_base:
            print("No filename provided. Returning to menu.")
            return

        # Add .xlsx if not provided
        filename = file_base if file_base.lower().endswith('.xlsx') else f"{file_base}.xlsx"

        if not os.path.exists(filename):
            print(f"File '{filename}' not found. Returning to menu.")
            return

        # Load the Excel sheet
        workbook = load_workbook(filename=filename)
        sheet = workbook.active

        # Ask the user for the target columns
        column_letter = input("Enter the column letter for phone numbers (e.g., C): ").strip()
        if not column_letter:
            print("\nError: Phone number column cannot be empty. Returning to menu.")
            return

        name_column_letter = input("Enter the column letter for names (e.g., A): ").strip()
        if not name_column_letter:
            print("\nError: Name column cannot be empty. Returning to menu.")
            return

        course_column_letter = input("Enter the column letter for the course (e.g., B): ").strip()
        if not course_column_letter:
            print("\nError: Course column cannot be empty. Returning to menu.")
            return

        # Ask the user for the ID prefix
        id_prefix = input("Enter prefix for unique IDs (e.g., py): ").strip()
        if not id_prefix:
            id_prefix = "py"

        # Ask user for the ID column
        id_column_letter = input("Enter the column letter for storing IDs (e.g., K): ").strip().upper()
        if not id_column_letter:
            id_column_letter = 'K'

        # Convert column letters to numbers
        column_index = column_index_from_string(column_letter)
        name_column_index = column_index_from_string(name_column_letter)
        course_column_index = column_index_from_string(course_column_letter)
        id_col_index = column_index_from_string(id_column_letter)

        # Set header for ID column if it's not already there
        if not sheet.cell(row=1, column=id_col_index).value:
            sheet.cell(row=1, column=id_col_index).value = 'ID'

        # Helper to keep digits only
        def digits_only(s):
            return ''.join(ch for ch in str(s) if ch.isdigit())

        # Iterate rows starting from the second row
        max_row = sheet.max_row
        id_counter = 1
        for row_idx in range(2, max_row + 1):
            phone_cell = sheet.cell(row=row_idx, column=column_index)
            name_cell = sheet.cell(row=row_idx, column=name_column_index)
            course_cell = sheet.cell(row=row_idx, column=course_column_index)

            if not phone_cell.value:
                # Skip empty phone cells
                continue

            raw_phone = str(phone_cell.value).strip()
            digits = digits_only(raw_phone)
            if not digits:
                print(f"Row {row_idx}: no digits found in phone value '{raw_phone}' — skipping")
                continue

            # Apply prefix rules requested: if starts with 0 -> add +2, otherwise add +20
            if digits.startswith('0'):
                phone_number = "+2" + digits
            else:
                phone_number = "+20" + digits

            name = name_cell.value if name_cell.value else ""
            course = course_cell.value if course_cell.value else ""

            # Generate and write unique ID
            unique_id = f"{id_prefix}{id_counter}"
            sheet.cell(row=row_idx, column=id_col_index).value = unique_id

            message = f"سلام عليكم اي الاخبار يا{name}انت كنت سجلت معانا في كورس {course} - معرفك: {unique_id}"

            print(f"Sending to {phone_number} (row {row_idx}) — id: {unique_id} — name: '{name}' course: '{course}'")

            try:
                # sendwhatmsg_instantly opens WhatsApp Web and pastes the message
                # wait_time is how long the function waits before typing — keep it short
                pywhatkit.sendwhatmsg_instantly(phone_number, message, wait_time=20)
                # give the browser a moment, then press Enter to ensure send
                time.sleep(5)
                pyautogui.press('enter')

            except Exception as e_send:
                print(f"Failed to send to {phone_number}: {e_send}")

            id_counter += 1
            # Wait 25 seconds before sending the next message
            print("Waiting 25 seconds before next message...")
            time.sleep(25)

        # Save the workbook with the new IDs
        workbook.save(filename)
        print(f"\nWorkbook '{filename}' saved successfully with IDs in column {id_column_letter}.")
        print("All messages have been processed.")

    except ValueError as e:
        print(f"\nAn error occurred: {e}. Please enter a valid column letter (e.g., A, B, K).")
        print("Returning to the main menu.")
    except Exception as e:
        print(f"\nAn unexpected error occurred: {e}")
        print("Returning to the main menu.")

def main():
    """Main function to run the terminal application."""
    while True:
        display_menu()
        choice = input("Enter your choice (1-2): ").strip()

        if choice == '1':
            send_messages_flow()
            input("\nPress Enter to return to the main menu...")
        elif choice == '2':
            print("Exiting application. Goodbye!")
            break
        else:
            print("Invalid choice. Please try again.")
            time.sleep(2)

if __name__ == "__main__":
    main()
