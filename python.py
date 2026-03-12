import pandas as pd

# Load the combined data
input_csv = "Zonzen_Q1_Combined_SLP.csv"
output_excel = "Zonzen_Q1_Report_Styled.xlsx"

try:
    df = pd.read_csv(input_csv)

    # Create an Excel writer object using xlsxwriter engine
    writer = pd.ExcelWriter(output_excel, engine='xlsxwriter')
    df.to_excel(writer, sheet_name='Quarterly SLP', index=False)

    workbook  = writer.book
    worksheet = writer.sheets['Quarterly SLP']

    # --- DEFINE STYLES ---
    # Header: Blue background, White bold text
    header_format = workbook.add_format({
        'bold': True,
        'text_wrap': True,
        'valign': 'vcenter',
        'align': 'center',
        'fg_color': '#0070C0', # Deep Blue
        'font_color': 'white',
        'border': 1
    })

    # Rows: Pink background for data
    row_format = workbook.add_format({
        'fg_color': '#FFD1DC', # Pastel Pink
        'border': 1
    })

    # Currency format for amounts
    money_format = workbook.add_format({
        'num_format': '#,##0.00',
        'fg_color': '#FFD1DC',
        'border': 1
    })

    # --- APPLY FORMATTING ---
    # Apply header format
    for col_num, value in enumerate(df.columns.values):
        worksheet.write(0, col_num, value, header_format)

    # Apply row formatting and column widths
    worksheet.set_column('A:B', 12) # Month, Type
    worksheet.set_column('C:C', 10) # Branch
    worksheet.set_column('D:D', 18) # TIN
    worksheet.set_column('E:E', 35) # Payee
    worksheet.set_column('F:F', 45) # Address
    worksheet.set_column('G:H', 15, money_format) # Amounts

    # Format the rest of the cells with pink background
    for row in range(1, len(df) + 1):
        worksheet.set_row(row, None, row_format)

    writer.close()
    print(f"✨ Styled Excel created: {output_excel}")

except FileNotFoundError:
    print("Error: 'Zonzen_Q1_Combined_SLP.csv' not found in the folder.")