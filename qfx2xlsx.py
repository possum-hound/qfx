'''
This script processes a QFX file and converts it to an Excel file.
The script performs the following steps:
1. Parses command-line arguments to get the input QFX file path
    and output Excel file path.
2. Reads the QFX file and extracts transaction data.
3. Converts the extracted data into a pandas DataFrame.
4. Renames the DataFrame columns to more user-friendly names.
5. Applies data type conversions to the columns
    (e.g., converting date strings to datetime o:write_formatted_excelbjects,
     transaction amounts to floats, and check numbers to integers).
6. Writes the DataFrame to an Excel file with appropriate formatting.
Functions:
- dateposted_to_date(date): Converts a date string
    in the format 'YYYYMMDDHHMMSS' to a datetime object.
- trnamt_to_float(trnamt): Converts a string representation of a transaction amount to a float.
- checknum_to_int(checknum): Converts a string representation of a check number to an integer.
Command-line Arguments:
- ofx_file_path (str): Path to the QFX file.
- excel_file_path (str): Path to save the Excel file.
Example usage:
$ python ofx2xlsx.py /path/to/input.qfx /path/to/output.xlsx 
'''

import re
from datetime import datetime
import argparse

import pandas as pd

def dateposted_to_date(date):
    """
    Convert OFX date string to datetime object.
    Expected format: YYYYMMDDHHMMSS (ISO 8601 extended)
    Returns None if conversion fails.
    """
    date_format = "%Y%m%d%H%M%S"
    try:
        return datetime.strptime(date, date_format)
    except ValueError:
        print(f"Error: Incorrect date format for date {date}")
        return None


def trnamt_to_float(trnamt):
    """
    Convert transaction amount string to float.
    Returns None on failure (note: current implementation doesn't return in except block).
    """
    try:
        return float(trnamt)
    except (ValueError, TypeError) as e:
        print(f"Error converting trnamt to float: {e}")


def checknum_to_int(checknum):
    """
    Convert check number string to integer if it's numeric.
    Returns None for non-numeric strings or conversion failures.
    """
    try:
        if isinstance(checknum, str) and checknum.isdigit():
            return int(checknum)
    except (ValueError, TypeError) as e:
        print(f"Error converting checknum to int: {e}")
    return None


# Compile regex patterns for parsing QFX file
# Match transaction start tags
trans = re.compile(r'<STMTTRN>', re.UNICODE)
# Match field names (tags)
field = re.compile(r'((?<=<)[.A-Z0-9]+(?=>[^<]))', re.UNICODE)
# Match data between tags
data = re.compile(r'(?<=>)[^<\^\n]+', re.UNICODE)


# Set up command line argument parser
parser = argparse.ArgumentParser(description="Process QFX file.")
parser.add_argument("ofx_file_path", type=str, help="Path to the QFX file")
parser.add_argument("excel_file_path", type=str,
                    help="Path to save the Excel file")
args = parser.parse_args()

transactions = []

# Read and parse the QFX file
with open(args.ofx_file_path, "r") as f:
    for line in f:

        if trans.match(line):

            fl = field.findall(line)
            dt = data.findall(line)
            # Verify field and data counts match
            if len(fl) == len(dt):
                transactions.append(dict(zip(fl, dt)))
            else:
                print(f"Warning: Mismatched lengths for \
                        fields and data on line: {line}")


# Convert transactions to DataFrame
df = pd.DataFrame(transactions)

# Rename columns to more readable format
df.rename(columns={
    "FITID": "Id",
    "DTPOSTED": "Date",
    "TRNTYPE": "Type",
    "NAME": "Name",
    "CHECKNUM": "Check Num",
    "TRNAMT": "Amount",
    "MEMO": "Memo"},
          inplace=True)


# Convert data types
df["Amount"] = df["Amount"].apply(trnamt_to_float)
df["Date"] = df["Date"].apply(dateposted_to_date)
df["Check Num"] = df["Check Num"].apply(checknum_to_int)


# Create an Excel writer using xlsxwriter
def apply_column_formats(worksheet):
    worksheet.set_column("A:A", 15)
    worksheet.set_column("B:B", 15)
    worksheet.set_column("C:C", 10)
    worksheet.set_column("D:D", 40)
    worksheet.set_column("E:E", 10)
    worksheet.set_column("F:F", 15)
    worksheet.set_column("G:G", 30)


def create_table_settings(df):
    return [{"header": header} for header in df.columns]


def format_date_column(worksheet, df, date_fmt):
    for inx, value in enumerate(df["Date"]):
        worksheet.write_datetime(inx + 1, 1, value, date_fmt)


def format_amount_column(worksheet, df, currency_fmt):
    for inx, value in enumerate(df["Amount"]):
        worksheet.write_number(inx + 1, 5, value, currency_fmt)


def create_format_objects(workbook):
    return {
        'currency': workbook.add_format({"num_format": "$#,##0.00"}),
        'date': workbook.add_format({"num_format": "mm/dd/yyyy"})
    }


def write_formatted_excel(df, excel_path):
    writer = pd.ExcelWriter(excel_path, engine="xlsxwriter")

    # Get workbook and worksheet objects
    workbook = writer.book
    worksheet = writer.sheets["Sheet1"]

    # Get dimensions and create table
    (max_row, max_col) = df.shape
    column_settings = create_table_settings(df)
    worksheet.add_table(0, 0, max_row, max_col - 1,
                        {"columns": column_settings})

    # Create and apply formats
    formats = create_format_objects(workbook)
    format_date_column(worksheet, df, formats['date'])
    format_amount_column(worksheet, df, formats['currency'])

    # Apply column widths
    apply_column_formats(worksheet)

    writer.close()


# Main execution
try:
    write_formatted_excel(df, args.excel_file_path)
except ValueError as e:
    if "Invalid extension" in str(e):
         print(f"Error: Cannot write to \
                {args.excel_file_path}\
                - xlsxwriter only supports .xlsx files")
        print("Please provide a filename with .xlsx extension")
    else:
        raise e
