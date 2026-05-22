import openpyxl
import json
import os

def get_sheet_structure(xlsx_path: str, sheet_name: str = 'Livros Físicos', max_rows: int = 10):
    """
    Reads the header and first few rows of the given sheet to describe its structure.
    Args:
        xlsx_path (str): Path to the XLSX file.
        sheet_name (str): Name of the sheet to analyze.
        max_rows (int): Number of rows to preview.
    Returns:
        dict: Structure with headers and sample rows.
    """
    wb = openpyxl.load_workbook(xlsx_path, read_only=True)
    if sheet_name not in wb.sheetnames:
        raise ValueError(f"Sheet '{sheet_name}' not found.")
    ws = wb[sheet_name]
    data = []
    for i, row in enumerate(ws.iter_rows(values_only=True)):
        data.append([str(cell) if cell is not None else '' for cell in row])
        if i >= max_rows:
            break
    wb.close()
    return {'headers': data[0], 'sample_rows': data[1:]}

if __name__ == "__main__":
    xlsx_file = os.path.join(os.path.dirname(__file__), 'template_mercado_livre_livros_fisicos.xlsx')
    structure = get_sheet_structure(xlsx_file)
    print(json.dumps(structure, ensure_ascii=False, indent=2))
