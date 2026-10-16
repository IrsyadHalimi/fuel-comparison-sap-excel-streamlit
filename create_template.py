import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
import os

print("Creating template Excel files...")

# Create sample SAP data
sap_data = {
    'Equipment': ['EQ001', 'EQ002', 'EQ003', 'EQ004', 'EQ005'],
    'Description': ['Excavator', 'Dozer', 'Wheel Loader', 'Grader', 'Compactor'],
    'Quantity': [10, 15, 8, 12, 5],
    'Fuel_Consumption_L': [150, 200, 120, 100, 50],
    'Hour_Used': [480, 520, 360, 400, 240]
}
sap_df = pd.DataFrame(sap_data)

# Create sample Excel data (with some intentional differences for demo)
excel_data = {
    'Equipment': ['EQ001', 'EQ002', 'EQ003', 'EQ004', 'EQ005'],
    'Description': ['Excavator', 'Dozer', 'Wheel Loader', 'Grader', 'Compactor'],
    'Quantity': [10, 16, 8, 12, 5],  # EQ002 berbeda
    'Fuel_Consumption_L': [150, 200, 125, 100, 50],  # EQ003 berbeda
    'Hour_Used': [480, 520, 360, 400, 240]
}
excel_df = pd.DataFrame(excel_data)

# Save to Excel
output_file = 'TEMPLATE_SAP_Example.xlsx'
with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
    sap_df.to_excel(writer, sheet_name='SAP Data', index=False)
    excel_df.to_excel(writer, sheet_name='Local Data', index=False)

    # Format worksheets
    for sheet_name in ['SAP Data', 'Local Data']:
        worksheet = writer.sheets[sheet_name]
        # Format header
        for cell in worksheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
            cell.alignment = Alignment(horizontal='center', vertical='center')

        # Auto-adjust column widths
        for column in worksheet.columns:
            max_length = 0
            column_letter = column[0].column_letter
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 2, 50)
            worksheet.column_dimensions[column_letter].width = adjusted_width

print(f"Created: {output_file}")
print("This template shows example SAP vs Local Excel data comparison")
print("Use this as reference for your actual data format")
