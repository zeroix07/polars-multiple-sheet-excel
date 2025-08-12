import polars as pl
import xlsxwriter
from datetime import datetime

def create_multi_sheet_excel(data_dict, filename):
    """
    Create Excel file with multiple sheets from Polars DataFrames
    
    Args:
        data_dict: Dictionary with {sheet_name: polars_dataframe}
        filename: Output Excel file path
    """
    
    with xlsxwriter.Workbook(filename) as workbook:
        # Define formats
        header_format = workbook.add_format({
            'bold': True,
            'bg_color': '#D7E4BC',
            'border': 1
        })
        
        date_format = workbook.add_format({
            'num_format': 'yyyy-mm-dd',
            'border': 1
        })
        
        cell_format = workbook.add_format({'border': 1})
        
        # Create each sheet
        for sheet_name, df in data_dict.items():
            # Clean sheet name for Excel compatibility
            clean_name = clean_sheet_name(sheet_name)
            worksheet = workbook.add_worksheet(clean_name)
            
            # Write headers with formatting
            for col_idx, col_name in enumerate(df.columns):
                worksheet.write(0, col_idx, col_name, header_format)
            
            # Write data with proper formatting
            for row_idx, row_data in enumerate(df.iter_rows(), 1):
                for col_idx, value in enumerate(row_data):
                    col_name = df.columns[col_idx].lower()
                    
                    # Apply date formatting for date columns
                    if 'date' in col_name and value is not None:
                        if isinstance(value, (datetime, pl.Date)):
                            worksheet.write_datetime(row_idx, col_idx, value, date_format)
                        else:
                            worksheet.write(row_idx, col_idx, value, cell_format)
                    else:
                        worksheet.write(row_idx, col_idx, value, cell_format)
            
            # Auto-adjust column widths
            for col_idx, col_name in enumerate(df.columns):
                max_length = max(
                    len(str(col_name)),
                    df.select(pl.col(col_name).cast(pl.Utf8).str.len_chars().max()).item() or 0
                )
                worksheet.set_column(col_idx, col_idx, min(max_length + 2, 50))

def clean_sheet_name(name):
    """Clean sheet name for Excel compatibility"""
    invalid_chars = ['/', '\\', '*', '?', ':', '[', ']']
    clean_name = str(name)
    for char in invalid_chars:
        clean_name = clean_name.replace(char, '_')
    return clean_name[:31]  # Excel limit

# Example usage
def example_usage():
    # Create sample data
    df1 = pl.DataFrame({
        'date': ['2025-01-01', '2025-01-02', '2025-01-03'],
        'amount': [100, 200, 300],
        'description': ['Payment A', 'Payment B', 'Payment C']
    }).with_columns(pl.col('date').str.strptime(pl.Date, '%Y-%m-%d'))
    
    df2 = pl.DataFrame({
        'transaction_date': ['2025-01-01', '2025-01-02'],
        'total': [1500, 2500],
        'status': ['Completed', 'Pending']
    }).with_columns(pl.col('transaction_date').str.strptime(pl.Date, '%Y-%m-%d'))
    
    # Dictionary of sheets
    sheets_data = {
        'Daily Payments': df1,
        'Summary Report': df2,
        'Analysis/Overview': df1  # Will be cleaned to 'Analysis_Overview'
    }
    
    # Create multi-sheet Excel
    create_multi_sheet_excel(sheets_data, 'multi_sheet_report.xlsx')
    print("Multi-sheet Excel created successfully!")

# Alternative approach using Polars native Excel writer (simpler but less control)
def create_with_polars_native(data_dict, filename):
    """
    Alternative using Polars native Excel support
    Note: Less formatting control but simpler
    """
    with pl.ExcelWriter(filename) as writer:
        for sheet_name, df in data_dict.items():
            clean_name = clean_sheet_name(sheet_name)
            df.write_excel(writer, worksheet=clean_name)

if __name__ == "__main__":
    example_usage()