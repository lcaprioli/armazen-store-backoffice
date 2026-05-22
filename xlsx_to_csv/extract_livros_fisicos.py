import openpyxl
import os

def extract_livros_fisicos_sheet(xlsx_path: str, output_path: str):
    """
    Extracts the 'Livros Físicos' sheet from the XLSX template and saves it as a new XLSX file.
    Args:
        xlsx_path (str): Path to the input XLSX file.
        output_path (str): Path to the output XLSX file.
    """
    wb = openpyxl.load_workbook(xlsx_path)
    if 'Livros Físicos' not in wb.sheetnames:
        raise ValueError("Sheet 'Livros Físicos' not found in template.")
    ws = wb['Livros Físicos']
    new_wb = openpyxl.Workbook()
    new_ws = new_wb.active
    new_ws.title = 'Livros Físicos'
    for row in ws.iter_rows(values_only=True):
        new_ws.append(row)
    new_wb.save(output_path)
    new_wb.close()
    wb.close()

if __name__ == "__main__":
    xlsx_file = os.path.join(os.path.dirname(__file__), 'templates/template_mercado_livre.xlsx')
    output_file = os.path.join(os.path.dirname(__file__), 'template_mercado_livre_livros_fisicos.xlsx')
    extract_livros_fisicos_sheet(xlsx_file, output_file)
    print(f"Extracted 'Livros Físicos' to {output_file}")
