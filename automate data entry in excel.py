import openpyxl

def create_excel_file(file_path, data):
    workbook = openpyxl.Workbook()
    sheet = workbook.active

    for row_index, row_data in enumerate(data, start=1):
        for col_index, value in enumerate(row_data, start=1):
            sheet.cell(row=row_index, column=col_index, value=value)

    workbook.save(file_path)
    print(f"Excel file saved at {file_path}")

# Example usage
data = [
    ["Name", "Age", "City"],
    ["Alice", 30, "New York"],
    ["Bob", 25, "Los Angeles"],
    ["Charlie", 35, "Chicago"]
]

create_excel_file("path/to/your/file.xlsx", data)
