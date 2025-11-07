# 🚀 WhatsApp & Excel Automation Suite 🤖

This project contains two powerful Python scripts designed to streamline your workflow for processing Excel data and sending personalized bulk WhatsApp messages.
## Installation

1.  **Clone the repository:**
    ```bash
    git clone https://github.com/11FaZe11/What-sApp-Auto-Sender
    ```


## ✨ Features

### 📊 Excel Data Processor (`process_excel.py`)

A beautiful and intuitive terminal application that splits a main Excel file into multiple smaller files based on the unique values in a specified column.

-   🎨 **Interactive UI**: Built with `rich` for a modern user experience, including styled panels, clear prompts, and a live progress bar.
-   💅 **Preserves Styling**: The output Excel files retain the exact same styling, formatting, colors, and column widths as the original file.
-   ⚙️ **Dynamic Configuration**: Prompts you for the input file name, output folder, and the column to process—no code editing needed.
-   🗂️ **Automatic File Naming**: Output files are automatically named after the unique values found in the processing column (e.g., `Math.xlsx`, `Science.xlsx`).
-   🧹 **Clean Output Data**: In each generated file, the processed column is cleaned to contain only a single, relevant value (e.g., just "Math").

### 📱 WhatsApp Messenger (`main.py`)

A robust terminal application that reads contact information from an Excel file and sends personalized WhatsApp messages automatically.

-   💬 **Bulk Messaging**: Effortlessly sends messages to multiple contacts listed in any Excel sheet.
-   ✍️ **Personalization**: Automatically includes the recipient's name and course in each message for a personal touch.
-   🎯 **Dynamic Column Selection**: Asks you to specify the columns for phone numbers, names, and courses, making it adaptable to any sheet layout.
-   🇪🇬 **Smart Phone Number Formatting**: Automatically adds the correct Egyptian country code prefix (`+2` or `+20`) to phone numbers.
-   🆔 **Unique ID Generation**: Generates a unique ID for each message sent and saves it back to the Excel file for easy tracking and reference.
-   🤖 **Reliable Sending**: Uses `pywhatkit` and `pyautogui` to automate sending messages through WhatsApp Web, including pressing "Enter" to ensure the message is sent.

## 📋 Requirements

First, make sure you have Python installed on your system. Then, open your terminal and run the following command to install all the necessary libraries:

```bash
pip install -r requirements.txt
```

The `requirements.txt` file should include:
- `pandas`
- `openpyxl`
- `rich`
- `pywhatkit`
- `pyautogui`

## 📖 How to Use

The workflow is a simple two-step process: first, you split your main Excel file into smaller, course-specific files, and then you send messages to the contacts in those files.

### Step 1: 🌪️ Splitting Your Excel File

Use the **Excel Processor** to split your main responses file (`responses.xlsx`) into separate files for each course.

1.  **Run the script** in your terminal:
    ```bash
    python process_excel.py
    ```
2.  **Enter the input file name** when prompted (e.g., `responses`). You don't need to add the `.xlsx` extension.
3.  **Enter the desired output folder name** (e.g., `courses_output`). This folder will be created for you if it doesn't exist.
4.  **Enter the column letter** that contains the comma-separated course values (e.g., `B`).

The script will then work its magic, creating a new, perfectly styled Excel file for each unique course in the output folder you specified.

### Step 2: 📲 Sending WhatsApp Messages

Now, use the **WhatsApp Messenger** to send personalized messages using the files you just created.

> **Important**: This script uses WhatsApp Web. For it to work, you must be logged into WhatsApp on your default web browser.

1.  **Run the script** in your terminal:
    ```bash
    python main.py
    ```
2.  **Choose option `1`** from the menu to start the messaging process.
3.  **Enter the Excel filename** you want to use (e.g., `Math` from the `courses_output` folder).
4.  **Enter the column letters** for phone numbers, names, and the course as requested.
5.  **Enter a prefix** for the unique IDs that will be generated (e.g., `py`).
6.  **Enter the column letter** where you want the unique IDs to be stored (e.g., `K`).

The script will take over, opening WhatsApp Web and sending the personalized messages one by one. Sit back and watch the automation happen!


