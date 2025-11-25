from openpyxl import load_workbook, Workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment, PatternFill
import re, base64
from io import BytesIO


def to_number(value):
    try:
        return float(value)
    except:
        return 0
#indentation is imp
# ---------------------------------------------------
# STEP 1: Split the original file into multiple sheets
# ---------------------------------------------------
def process_excel_data(excel_base64):
    
    excel_bytes = base64.b64decode(excel_base64)
    excel_buffer = BytesIO(excel_bytes)
    source_wb = load_workbook(excel_buffer)
    source_ws = source_wb.active

    # Create new workbook to hold all separated tables
    split_wb = Workbook()
    first_sheet = True
    table_count = 0
    current_table = []

    '''
    ##############################################################################################
    This function is used to extract the MN (Device Names which used for sheetnames later)
    ##############################################################################################
    '''

    def get_unique_device_labels(ws):
        # Read column B including duplicates
        row_data = [cell.value for cell in ws["B"] if cell.value is not None]

        # Keep unique values while preserving order
        unique_values = []
        for value in row_data:
            if value not in unique_values:
                unique_values.append(value)

        unique_values.remove("Device Label")
        
        values = [re.search(r'[\[\(](.*?)[\]\)]', item).group(1) for item in unique_values if re.search(r'[\[\(](.*?)[\]\)]', item)]

        #print("Extracted Device Labels:", values)

        return values
    
    '''
    ###################################################################################################################################
    This section splits the source worksheet into multiple sheets based on blank rows

    What it does? Remove Empty rows and create new sheets for each table found. But it negative falling loop, 
    that means it process first table and load value, then in next break create the sheet that means at next table or first table end
    so last table will not process until we add extra code after loop to handle last table if no trailing blank row
    ####################################################################################################################################
    '''
    for row in source_ws.iter_rows(values_only=True):
        # Detect blank row → table boundary
        if all(cell is None for cell in row):
            if current_table:
                table_count += 1
                sheet_name = f"Table_{table_count}"

                if first_sheet:
                    new_ws = split_wb.active
                    new_ws.title = sheet_name
                    first_sheet = False
                else:
                    new_ws = split_wb.create_sheet(title=sheet_name)

                # Write the table data
                for r_idx, r_data in enumerate(current_table, start=1):
                    for c_idx, value in enumerate(r_data, start=1):
                        new_ws.cell(row=r_idx, column=c_idx, value=value)

                # Delete first row (header cleanup)
                new_ws.delete_rows(1)
                current_table = []
        else:
            current_table.append(row)

    # Handle last table if no trailing blank row
    if current_table:
        table_count += 1
        sheet_name = f"Table_{table_count}"
        new_ws = split_wb.create_sheet(title=sheet_name)
        for r_idx, r_data in enumerate(current_table, start=1):
            for c_idx, value in enumerate(r_data, start=1):
                new_ws.cell(row=r_idx, column=c_idx, value=value)
        new_ws.delete_rows(1)

    device_labels = get_unique_device_labels(source_ws)

    for i, sheet in enumerate(split_wb.worksheets):
        if i < len(device_labels):
            sheet.title = str(device_labels[i])


   
    '''
    ###################################################################################################################################
    This section reformats each separated sheet into the desired layout, Row and Column transpose and data manipulation
    ###################################################################################################################################
    '''
    # Create final formatted workbook
    formatted_wb = Workbook()
    first_output = True

    for sheet_name in split_wb.sheetnames:
        ws = split_wb[sheet_name]

        # Create new sheet in final workbook
        if first_output:
            new_ws = formatted_wb.active
            new_ws.title = sheet_name
            first_output = False
        else:
            new_ws = formatted_wb.create_sheet(title=sheet_name)

        # ---- Reformatting starts ----
        # Get second row (headers)
        #row_data = [cell.value for cell in ws[2] if cell.value is not None]
        ws_row = ws[2]   # row 2
        row_data = []

        # 1. Hardcode first index
        row_data.append("Device")

        # 2. Read the entire row (values only)
        values = [cell.value for cell in ws_row]

        # Start from 3rd column → index 2 (0-based)
        start = 2

        # Part A: From col3 to next 80 columns → take alternate
        # Example: take col3, skip col4, take col5, skip col6, etc.
        end = start + 80   # 3rd col + 80 columns

        for i in range(start, min(end, len(values))):
            if (i - start) % 2 == 0:     # take every alternate column
                row_data.append(values[i])

        row_data.append("")  # Add empty column as separator

        # Part B: After 80 columns → take all values
        for i in range(end, len(values)):
            row_data.append(values[i])

        #print(row_data)
        # Write headers vertically in col A
        for i, value in enumerate(row_data, start=1):
            new_ws.cell(row=i+1, column=1, value=value)
            #print(value)

        # Get column A (skipping top two rows)
        column_data = [cell.value for cell in ws['A']][2:-1]    # skip first two rows and last row
        #print("Column Data:", column_data)

        # Write horizontally, merging every 3 columns
        for i, value in enumerate(column_data, start=1):
            new_ws.cell(row=1, column=i*3-1, value=value)
            new_ws.merge_cells(start_row=1, start_column=i*3-1, end_row=1, end_column=i*3+1)


        '''
        ###################################################################################################################################
        This section load Time Count data into new formatted sheet, 3rd column time per count , hardcoded for 40 values
        ###################################################################################################################################
        '''
        # Start writing position
        col1_pos = 2
        col2_pos = 3

        # Loop through rows from 3rd onwards
        for row_index in range(2, ws.max_row-1):  # skip first two rows and last 
            row_data = [cell for cell in ws[row_index + 1]][2:]  # skip first two cols and last col
            row_values = [cell.value for cell in row_data]

            col1_data = row_values[::2]
            col2_data = row_values[1::2]

            
            # FIRST 40 VALUES → write from row 3
            for i, value in enumerate(col1_data[:40], start=1):
                new_ws.cell(row=i+2, column=col1_pos, value=value)

            for i, value in enumerate(col2_data[:40], start=1):
                new_ws.cell(row=i+2, column=col2_pos, value=value)

            
            '''
            ###################################################################################################################################
            After Reasons load this value (count and times) used for APQ
            ###################################################################################################################################
            '''
            base_row = 43   # same offset used earlier

            new_ws.cell(row=base_row + 1, column=col1_pos, value=row_values[80])

            new_ws.cell(row=base_row + 2, column=col2_pos, value=row_values[81])
            new_ws.cell(row=base_row + 3, column=col2_pos, value=row_values[82])
            new_ws.cell(row=base_row + 4, column=col2_pos, value=row_values[83])

            new_ws.cell(row=base_row + 5, column=col1_pos, value=row_values[84])
            new_ws.cell(row=base_row + 6, column=col1_pos, value=row_values[85])
                
            
            new_ws.cell(row=base_row + 7, column=1, value="")
            new_ws.cell(row=base_row + 8, column=1, value="Accounted  Down Time (Mins)")
            new_ws.cell(row=base_row + 9, column=1, value="Unaccounted Down Time (Mins)")


            
            new_ws.cell(row=base_row + 11, column=1, value="Availability %")
            new_ws.cell(row=base_row + 12, column=1, value="Performance %")
            new_ws.cell(row=base_row + 13, column=1, value="Quality %")
            new_ws.cell(row=base_row + 14, column=1, value="OEE %")

            col1_pos += 3
            col2_pos += 3

        # Add "Count", "Time", "Count/Time" headers
        headers = ["Count", "Time(mins)", "Time/Count"]
        for i in range(len(column_data)):
            col_start = i * 3 + 2
            for j, header in enumerate(headers):
                new_ws.cell(row=2, column=col_start + j, value=header)
                
        '''
        ###################################################################################################################################
        Seconds to Minutes conversion for Time columns and Add formulas for Count/Time columns
        ###################################################################################################################################
        '''
        for i in range(len(column_data)):
            time_col_index = (i * 3) + 3  # "Time" is the 2nd column in each 3-col block
            time_col_letter = get_column_letter(time_col_index)
            for row_idx in range(3, 43):  # ignore last 2 rows
                cell = new_ws[f"{time_col_letter}{row_idx}"]
                if cell.value is not None:
                    cell.value = round(cell.value / 60, 1)

        '''
        ###################################################################################################################################
        Every 3rd column add formula for Time/Count upto 40 reasons
        ###################################################################################################################################
        '''
        for i in range(len(column_data)):
            col_start = i * 3 + 2  # Count column
            count_col = get_column_letter(col_start)
            time_col = get_column_letter(col_start + 1)
            ratio_col = get_column_letter(col_start + 2)

            # Apply formula for all rows having data in Count column
            for row_idx in range(3, 43):  # upto 40 reasons
                new_ws.cell(
                    row=row_idx,
                    column=col_start + 2,
                    value=f"=IF({time_col}{row_idx}=0,0,ROUND({time_col}{row_idx}/{count_col}{row_idx},1))")
                
         

        '''
        ###################################################################################################################################
        Now Calculate the accounted and unaccounted time at the end of the sheet
        ###################################################################################################################################
        '''       
    
        
        start_col = 3  # Starting from column C (3rd column)

        for col in range(start_col, new_ws.max_column + 1, 3):   # every 3rd column
            total = 0

            # sum row 3 to 42
            for row in range(3, 42 + 1):
                value = new_ws.cell(row=row, column=col).value
                if isinstance(value, (int, float)):  # only numeric
                    total += value

            # write total at row 52
            new_ws.cell(row=51, column=col, value=total)


        start_col = 3 # Starting from column C (3rd column)

        for col in range(start_col, new_ws.max_column + 1, 3):
            col_letter = get_column_letter(col)
            v46 = to_number(new_ws[f"{col_letter}46"].value)
            v47 = to_number(new_ws[f"{col_letter}47"].value)
            v51 = to_number(new_ws[f"{col_letter}51"].value)
            formula = v47 - v46 - v51

            new_ws.cell(row=52, column=col).value = formula

        
        '''
        ###################################################################################################################################
        Availability %, Performance % and Quality % formulas
        ###################################################################################################################################
        '''       
        
        start_col = 3 # Starting from column C (3rd column)

        for col in range(start_col, new_ws.max_column + 1, 3):
            col_letter = get_column_letter(col)


            v45 = to_number(new_ws[f"{col_letter}45"].value)
            v51 = to_number(new_ws[f"{col_letter}51"].value)
            v52 = to_number(new_ws[f"{col_letter}52"].value)

            # Convert None to 0
            v45 = v45 or 0
            v51 = v51 or 0
            v52 = v52

            total = v45 + v51 + v52

            if total == 0:
                result = 0
            else:
                result = round((v45 / total) * 100, 1)
                # print(v45, v51, v52, col_letter,result, total)

            #formula = f"=ROUND(IF( ({col_letter}45 + {col_letter}52+{col_letter}51)=0, 0, ({col_letter}45/({col_letter}45 + {col_letter}52+{col_letter}51) ) * 100), 1)"

            new_ws.cell(row=54, column=col).value = result

        
        start_col = 2 # Starting from column C (3rd column)

        for col in range(start_col, new_ws.max_column + 1, 3):
            col_letter = get_column_letter(col)

            v44 = to_number(new_ws[f"{col_letter}44"].value)
            v48 = to_number(new_ws[f"{col_letter}48"].value)

            if v48 == 0:
                result = 0
            else:
                result = round((v44 / v48) * 100, 1)

            result = round(result, 1)   # final rounding to 1 decimal

            #formula = f"=ROUND(IF({col_letter}48=0, 0, ROUND(({col_letter}44/{col_letter}48) * 100, 1)), 1)"

            new_ws.cell(row=55, column=col+1).value = result

        
        start_col = 2 # Starting from column C (3rd column)

        for col in range(start_col, new_ws.max_column + 1, 3):
            col_letter = get_column_letter(col)

            v44 = to_number(new_ws[f"{col_letter}44"].value)
            v49 = to_number(new_ws[f"{col_letter}49"].value)

            total = v49 + v44

            if total == 0:
                result = 0
            else:
                result = round((v44 / total) * 100, 1)

            # Final rounding same as Excel
            result = round(result, 1)

            #formula = f"=ROUND(IF(({col_letter}49 + {col_letter}44)=0, 0, ROUND(({col_letter}44/({col_letter}49 + {col_letter}44)) * 100, 1)), 1)"

            new_ws.cell(row=56, column=col+1).value = result

        
        
        start_col = 3 # Starting from column C (3rd column)

        for col in range(start_col, new_ws.max_column + 1, 3):
            col_letter = get_column_letter(col)

            v54 = to_number(new_ws[f"{col_letter}54"].value)
            v55 = to_number(new_ws[f"{col_letter}55"].value)
            v56 = to_number(new_ws[f"{col_letter}56"].value)

            total = v55 * v56 * v54
            result = round(total / 10000, 1)

            # Final rounding same as Excel
            result = round(result, 1)

            #result = f"=ROUND(({col_letter}55*{col_letter_count}56 * {col_letter_count}57) / 10000, 1)"

            new_ws.cell(row=57, column=col).value = result
            
            red = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
            yellow = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
            green = PatternFill(start_color="00FF00", end_color="00FF00", fill_type="solid")
            #for cell in new_ws['C57:C100']:
            
            
            
        
    
        '''
        ###################################################################################################################################
        Copy and paste every 3rd column into contiguous columns for better readability only count/min
        ###################################################################################################################################
        '''       
        
        #print(column_data)
        # 1️⃣ Find last used column
        last_col = new_ws.max_column

        # 2️⃣ Copy first data column (Column C)
        source_col = 1   # Column A
        target_col = last_col + 3   # paste starts at lastcol + 2

        # Copy Column C → target_col
        for row in range(1, new_ws.max_row + 1):  # rows 1 to 43
            new_ws.cell(row=row, column=target_col).value = new_ws.cell(row=row, column=source_col).value

        #print(f"Copied Column C → {get_column_letter(target_col)}")


        # 3️⃣ Now copy every 3rd column starting from D (D, G, J, ...)
        paste_col = target_col + 1  # next column after C paste
        idx = 0  # Index for column_data list
        for col in range(4, new_ws.max_column, 3):
            col_letter = get_column_letter(col)
            target_letter = get_column_letter(paste_col)

            # Copy column data rows 1–43
            for row in range(1, 44):
                new_ws.cell(row=row, column=paste_col).value = new_ws.cell(row=row, column=col).value

            new_ws.cell(row=1, column=paste_col).value = column_data[idx]  # Header from column_data list
            '''
            ###################################################################################################################################
            Copy and paste PPM Parameters from column 1 and 2 to new pasted columns
            ###################################################################################################################################
            '''              
            new_ws.cell(row=44, column=paste_col).value = new_ws.cell(row=44, column=col-2).value
            new_ws.cell(row=45, column=paste_col).value = new_ws.cell(row=45, column=col-1).value            
            new_ws.cell(row=46, column=paste_col).value = new_ws.cell(row=46, column=col-1).value
            new_ws.cell(row=47, column=paste_col).value = new_ws.cell(row=47, column=col-1).value
            new_ws.cell(row=48, column=paste_col).value = new_ws.cell(row=48, column=col-2).value
            new_ws.cell(row=49, column=paste_col).value = new_ws.cell(row=49, column=col-2).value
            
            new_ws.cell(row=51, column=paste_col).value = new_ws.cell(row=51, column=col-1).value
            new_ws.cell(row=52, column=paste_col).value = new_ws.cell(row=52, column=col-1).value
            
            new_ws.cell(row=54, column=paste_col).value = new_ws.cell(row=54, column=col-1).value
            new_ws.cell(row=55, column=paste_col).value = new_ws.cell(row=55, column=col-1).value
            new_ws.cell(row=56, column=paste_col).value = new_ws.cell(row=56, column=col-1).value
            new_ws.cell(row=57, column=paste_col).value = new_ws.cell(row=57, column=col-1).value

            #print(f"Copied {col_letter} → {target_letter}")
            
            paste_col += 1   # next paste column
            idx += 1
            #print(idx)
        #--------------------------------------------------------------------------------------------------------------------
                
        '''
        ###################################################################################################################################
        Freeze and Final Formatting
        ###################################################################################################################################
        '''     
        insert_pos = new_ws.max_row + 1
        if insert_pos > 0:
            new_ws.insert_rows(insert_pos)



        new_ws.freeze_panes = "B3"

        for dimn in range(2, new_ws.max_column + 1):
            new_ws.column_dimensions[get_column_letter(dimn)].width = 25
            
        new_ws.column_dimensions['A'].width = 30

        # # Center all cells in the new formatted sheet
        # center_align = Alignment(horizontal="center", vertical="center")
        # for row in new_ws.iter_rows():
        #     for cell in row:
        #         if cell.value is not None:s
        #             cell.alignment = center_align
    
    buffer = BytesIO()
    formatted_wb.save(buffer)
    buffer.seek(0)
    base64_string = base64.b64encode(buffer.read()).decode("utf-8")
    return base64_string
    

result = process_excel_data(excel_base64)
print(result)