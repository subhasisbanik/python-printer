import os
import time
import logging
import win32print
import win32api

# Define the needed DEVMODE constants since pywin32 does not include them
DM_PAPERSIZE   = 0x00000002
DM_PAPERLENGTH = 0x00000004
DM_PAPERWIDTH  = 0x00000008

# Configure logging
logging.basicConfig(
    filename='print_jobs.log',
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s'
)

# Predefined paper sizes from Windows API (winuser.h)
PAPER_SIZES = {
    'Letter': 1,
    'Letter Small': 2,
    'Tabloid': 3,
    'Ledger': 4,
    'Legal': 5,
    'Statement': 6,
    'Executive': 7,
    'A3': 8,
    'A4': 9,
    'A4 Small': 10,
    'A5': 11,
    'B4': 12,
    'B5': 13,
    'Folio': 14,
    'Quarto': 15,
    '10x14': 16,
    '11x17': 17,
    'Note': 18,
    'Envelope #9': 19,
    'Envelope #10': 20,
    'Envelope #11': 21,
    'Envelope #12': 22,
    'Envelope #14': 23,
    'C Sheet': 24,
    'D Sheet': 25,
    'E Sheet': 26,
    'Envelope DL': 27,
    'Envelope C5': 28,     # <---- C5 envelope code
    'Envelope C3': 29,
    'Envelope C4': 30,
    'Envelope C6': 31,
    'Envelope C65': 32,
    'Envelope B4': 33,
    'Envelope B5': 34,
    'Envelope B6': 35,
    'Envelope': 36,
    'Envelope Monarch': 37,
    '6 3/4 Envelope': 38,
    'US Standard Fanfold': 39,
    'German Standard Fanfold': 40,
    'German Legal Fanfold': 41,
    'Iso B4': 42,
    'Japanese Postcard': 43,
    '9x11': 44,
    '10x11': 45,
    '15x11': 46,
}

def list_printers():
    printers = win32print.EnumPrinters(win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS)
    return [printer[2] for printer in printers]

def select_printer(printers):
    print("Available printers:")
    for i, printer in enumerate(printers):
        print(f"{i + 1}: {printer}")

    while True:
        choice = input("Enter the number of the printer to use (or type the printer name exactly): ").strip()
        if choice.isdigit():
            idx = int(choice) - 1
            if 0 <= idx < len(printers):
                return printers[idx]
            else:
                print("Invalid number. Please try again.")
        else:
            if choice in printers:
                return choice
            else:
                print("Printer name not found. Please try again.")

def choose_paper_size():
    print("\nAvailable paper sizes:")
    for i, name in enumerate(PAPER_SIZES.keys()):
        print(f"{i + 1}: {name}")
    print(f"{len(PAPER_SIZES) + 1}: Custom size (specify width and length)")

    while True:
        choice = input("Choose paper size number (or press Enter to skip and keep printer default): ").strip()
        if choice == "":
            return None  # No change, keep default
        if choice.isdigit():
            idx = int(choice) - 1
            if 0 <= idx < len(PAPER_SIZES):
                return list(PAPER_SIZES.items())[idx]
            elif idx == len(PAPER_SIZES):
                try:
                    width_mm = float(input("Enter paper width in millimeters: "))
                    length_mm = float(input("Enter paper length in millimeters: "))
                    return ("Custom", width_mm, length_mm)
                except ValueError:
                    print("Invalid input. Please enter numeric values.")
                    continue
            else:
                print("Invalid number. Please try again.")
        else:
            print("Invalid input. Please enter a number.")

def set_printer_paper_size(printer_name, paper_size_info):
    """Set printer paper size programmatically."""
    try:
        hPrinter = win32print.OpenPrinter(printer_name)
    except Exception as e:
        logging.error(f"Cannot open printer '{printer_name}': {e}")
        print(f"Error: Cannot open printer '{printer_name}': {e}")
        return False

    try:
        properties = win32print.GetPrinter(hPrinter, 2)
        devmode = properties["pDevMode"]

        if devmode is None:
            print("Printer driver did not provide DEVMODE structure; cannot set paper size.")
            win32print.ClosePrinter(hPrinter)
            return False

        if paper_size_info is None:
            # No change requested
            win32print.ClosePrinter(hPrinter)
            return True

        if paper_size_info[0] == "Custom":
            # Custom paper size: set PaperSize=0 and specify PaperWidth/PaperLength in tenths of mm
            _, width_mm, length_mm = paper_size_info
            devmode.PaperSize = 0
            devmode.PaperWidth = int(width_mm * 10)
            devmode.PaperLength = int(length_mm * 10)
            print(f"Setting custom paper size: width={width_mm}mm, length={length_mm}mm")
        else:
            name, paper_id = paper_size_info
            devmode.PaperSize = paper_id
            print(f"Setting paper size to: {name} (ID={paper_id})")

        # Set flags to indicate which fields have changed
        devmode.Fields |= DM_PAPERSIZE | DM_PAPERWIDTH | DM_PAPERLENGTH

        # Update the printer properties with the modified devmode
        properties["pDevMode"] = devmode
        win32print.SetPrinter(hPrinter, 2, properties, 0)

        print("Paper size set successfully (effective for subsequent print jobs).")
        logging.info(f"Paper size set to {paper_size_info} for printer '{printer_name}'")
        return True
    except Exception as e:
        logging.error(f"Failed to set paper size on printer '{printer_name}': {e}")
        print(f"Error setting paper size: {e}")
        return False
    finally:
        win32print.ClosePrinter(hPrinter)

def print_pdf(printer_name, pdf_path):
    try:
        logging.info(f"Sending to printer '{printer_name}': {pdf_path}")
        print(f"Printing {pdf_path} on {printer_name} ...")
        # 'printto' verb allows specifying printer name
        win32api.ShellExecute(
            0,
            "printto",
            pdf_path,
            f'"{printer_name}"',
            ".",
            0
        )
        logging.info(f"Print command sent successfully for {pdf_path}")
    except Exception as e:
        logging.error(f"Failed to print {pdf_path} on {printer_name}: {e}")
        print(f"Error printing {pdf_path}: {e}")

def main():
    pdf_folder = input("Enter the full path of the folder containing PDFs: ").strip()
    if not os.path.isdir(pdf_folder):
        print("Invalid folder path.")
        return

    printers = list_printers()
    if not printers:
        print("No printers found on this system!")
        return

    selected_printer = select_printer(printers)
    print(f"\nUsing printer: {selected_printer}")

    paper_size_info = choose_paper_size()
    if paper_size_info:
        success = set_printer_paper_size(selected_printer, paper_size_info)
        if not success:
            print("Warning: Paper size could not be set programmatically. " 
                  "Please set it manually in printer preferences if needed.")

    pdf_files = [f for f in os.listdir(pdf_folder) if f.lower().endswith('.pdf')]
    if not pdf_files:
        print("No PDF files found in the specified folder.")
        return

    delay_sec = input("Enter delay in seconds between print jobs (default 2): ").strip()
    try:
        delay_sec = float(delay_sec) if delay_sec else 2
    except ValueError:
        delay_sec = 2

    for pdf_file in pdf_files:
        pdf_path = os.path.join(pdf_folder, pdf_file)
        print_pdf(selected_printer, pdf_path)
        time.sleep(delay_sec)

    print("All print jobs sent. Check 'print_jobs.log' for details.")

if __name__ == "__main__":
    main()
