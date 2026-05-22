import openpyxl
import os

def xlsx_to_tsv(xlsx_path: str, tsv_path: str):
    """
    Converts the first sheet of an XLSX file to a plain text TSV (tab-separated) file.
    Args:
        xlsx_path (str): Path to the input XLSX file.
        tsv_path (str): Path to the output TSV file.
    """
    wb = openpyxl.load_workbook(xlsx_path, read_only=True)
    ws = wb.active
    with open(tsv_path, 'w', newline='', encoding='utf-8') as f:
        for row in ws.iter_rows(values_only=True):
            f.write('\t'.join([str(cell) if cell is not None else '' for cell in row]) + '\n')
    wb.close()

if __name__ == "__main__":
    # Example usage
    xlsx_file = os.path.join(os.path.dirname(__file__), '../downloaded_file.xlsx')
    tsv_file = os.path.join(os.path.dirname(__file__), '../converted_file.tsv')
    xlsx_to_tsv(xlsx_file, tsv_file)
    print(f"Converted {xlsx_file} to {tsv_file}")
