import openpyxl
import csv
import os

def xlsx_to_csv(xlsx_path: str, csv_path: str):
    """
    Converts the first sheet of an XLSX file to a plain text CSV file.
    Args:
        xlsx_path (str): Path to the input XLSX file.
        csv_path (str): Path to the output CSV file.
    """
    wb = openpyxl.load_workbook(xlsx_path, read_only=True)
    ws = wb.active
    with open(csv_path, 'w', newline='', encoding='utf-8') as f:
        writer = csv.writer(f)
        for row in ws.iter_rows(values_only=True):
            writer.writerow([str(cell) if cell is not None else '' for cell in row])
    wb.close()

if __name__ == "__main__":
    # Example usage
    xlsx_file = os.path.join(os.path.dirname(__file__), '../downloaded_file.xlsx')
    csv_file = os.path.join(os.path.dirname(__file__), '../converted_file.csv')
    xlsx_to_csv(xlsx_file, csv_file)
    print(f"Converted {xlsx_file} to {csv_file}")
