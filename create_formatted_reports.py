import pandas as pd
import numpy as np
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows

def create_formatted_hierarchical_summary():
    """
    Create a formatted hierarchical ZBM → ABM → TBM summary report
    """
    
    print("🔄 Creating Formatted Hierarchical ZBM Summary...")
    
    # Read the hierarchical data
    try:
        df = pd.read_csv('hierarchical_zbm_summary_20251005_180225.csv')
        print(f"✅ Loaded hierarchical data: {len(df)} records")
    except Exception as e:
        print(f"❌ Error loading hierarchical data: {e}")
        return
    
    # Create a new workbook
    wb = Workbook()
    
    # Remove default sheet
    wb.remove(wb.active)
    
    # Define styles
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    zbm_font = Font(bold=True, color="000000")
    zbm_fill = PatternFill(start_color="D9E2F3", end_color="D9E2F3", fill_type="solid")
    abm_font = Font(bold=True, color="000000")
    abm_fill = PatternFill(start_color="E7F3FF", end_color="E7F3FF", fill_type="solid")
    tbm_font = Font(color="000000")
    tbm_fill = PatternFill(start_color="F8F9FA", end_color="F8F9FA", fill_type="solid")
    
    border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    center_alignment = Alignment(horizontal='center', vertical='center')
    
    # Create main hierarchical summary sheet
    ws_main = wb.create_sheet("Hierarchical_Summary")
    
    # Define headers
    headers = [
        'Level', 'ZBM Code', 'ZBM Name', 'ZBM Email',
        'ABM Code', 'ABM Name', 'ABM Email',
        'TBM HQ', 'TBM Email',
        'Unique TBMs', 'Unique HCPs', 'Unique Requests',
        'Requests Raised', 'Request Cancelled/Out of Stock', 'Action Pending at HO',
        'Sent to HUB', 'Pending for Invoicing', 'Pending for Dispatch',
        'Requests Dispatched', 'Delivered', 'Dispatched & In Transit', 'RTO',
        'Incomplete Address', 'Doctor Non Contactable', 'Doctor Refused to Accept', 'Hold Delivery'
    ]
    
    # Write headers
    for col, header in enumerate(headers, 1):
        cell = ws_main.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center_alignment
        cell.border = border
    
    # Write data with proper formatting
    row = 2
    current_zbm = None
    current_abm = None
    
    for _, record in df.iterrows():
        # Determine styling based on level
        if record['Level'] == 'ZBM':
            current_zbm = record['ZBM_Code']
            current_abm = None
            font = zbm_font
            fill = zbm_fill
        elif record['Level'] == 'ABM':
            current_abm = record['ABM_Code']
            font = abm_font
            fill = abm_fill
        else:  # TBM
            font = tbm_font
            fill = tbm_fill
        
        # Write data
        data_row = [
            record['Level'],
            record['ZBM_Code'],
            record['ZBM_Name'],
            record['ZBM_Email'],
            record['ABM_Code'],
            record['ABM_Name'],
            record['ABM_Email'],
            record['TBM_HQ'],
            record['TBM_Email'],
            record['Unique_TBMs'],
            record['Unique_HCPs'],
            record['Unique_Requests'],
            record['Requests_Raised'],
            record['Request_Cancelled_Out_of_Stock'],
            record['Action_Pending_at_HO'],
            record['Sent_to_HUB'],
            record['Pending_for_Invoicing'],
            record['Pending_for_Dispatch'],
            record['Requests_Dispatched'],
            record['Delivered'],
            record['Dispatched_In_Transit'],
            record['RTO'],
            record['Incomplete_Address'],
            record['Doctor_Non_Contactable'],
            record['Doctor_Refused_to_Accept'],
            record['Hold_Delivery']
        ]
        
        for col, value in enumerate(data_row, 1):
            cell = ws_main.cell(row=row, column=col, value=value)
            cell.font = font
            cell.fill = fill
            cell.alignment = center_alignment
            cell.border = border
        
        row += 1
    
    # Auto-adjust column widths
    for column in ws_main.columns:
        max_length = 0
        column_letter = column[0].column_letter
        for cell in column:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
        adjusted_width = min(max_length + 2, 50)
        ws_main.column_dimensions[column_letter].width = adjusted_width
    
    # Create individual ZBM summary sheets
    zbms = df[df['Level'] == 'ZBM']['ZBM_Code'].unique()
    
    for zbm_code in zbms[:5]:  # Create sheets for first 5 ZBMs as example
        zbm_data = df[df['ZBM_Code'] == zbm_code]
        zbm_name = zbm_data.iloc[0]['ZBM_Name']
        
        # Create sheet name (Excel sheet names have limitations)
        sheet_name = f"{zbm_code}_{zbm_name[:20]}"  # Limit to 20 chars
        sheet_name = sheet_name.replace('/', '_').replace('\\', '_')[:31]  # Excel limit
        
        ws_zbm = wb.create_sheet(sheet_name)
        
        # Write ZBM header
        ws_zbm.cell(row=1, column=1, value=f"ZBM Summary: {zbm_name} ({zbm_code})")
        ws_zbm.cell(row=1, column=1).font = Font(bold=True, size=14)
        
        # Write headers
        for col, header in enumerate(headers, 1):
            cell = ws_zbm.cell(row=3, column=col, value=header)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = center_alignment
            cell.border = border
        
        # Write ZBM data
        row = 4
        for _, record in zbm_data.iterrows():
            if record['Level'] == 'ZBM':
                font = zbm_font
                fill = zbm_fill
            elif record['Level'] == 'ABM':
                font = abm_font
                fill = abm_fill
            else:
                font = tbm_font
                fill = tbm_fill
            
            data_row = [
                record['Level'],
                record['ZBM_Code'],
                record['ZBM_Name'],
                record['ZBM_Email'],
                record['ABM_Code'],
                record['ABM_Name'],
                record['ABM_Email'],
                record['TBM_HQ'],
                record['TBM_Email'],
                record['Unique_TBMs'],
                record['Unique_HCPs'],
                record['Unique_Requests'],
                record['Requests_Raised'],
                record['Request_Cancelled_Out_of_Stock'],
                record['Action_Pending_at_HO'],
                record['Sent_to_HUB'],
                record['Pending_for_Invoicing'],
                record['Pending_for_Dispatch'],
                record['Requests_Dispatched'],
                record['Delivered'],
                record['Dispatched_In_Transit'],
                record['RTO'],
                record['Incomplete_Address'],
                record['Doctor_Non_Contactable'],
                record['Doctor_Refused_to_Accept'],
                record['Hold_Delivery']
            ]
            
            for col, value in enumerate(data_row, 1):
                cell = ws_zbm.cell(row=row, column=col, value=value)
                cell.font = font
                cell.fill = fill
                cell.alignment = center_alignment
                cell.border = border
            
            row += 1
        
        # Auto-adjust column widths
        for column in ws_zbm.columns:
            max_length = 0
            column_letter = column[0].column_letter
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 2, 50)
            ws_zbm.column_dimensions[column_letter].width = adjusted_width
    
    # Save the workbook
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    output_file = f"formatted_hierarchical_summary_{timestamp}.xlsx"
    wb.save(output_file)
    
    print(f"✅ Successfully created formatted hierarchical summary: {output_file}")
    print(f"📊 Summary:")
    print(f"   - Main hierarchical sheet with all levels")
    print(f"   - Individual ZBM sheets for first 5 ZBMs")
    print(f"   - Proper formatting with color coding")
    print(f"   - ZBM level: Blue background")
    print(f"   - ABM level: Light blue background") 
    print(f"   - TBM level: Light gray background")

def create_individual_zbm_reports():
    """
    Create individual Excel reports for each ZBM
    """
    
    print("🔄 Creating Individual ZBM Reports...")
    
    # Read the hierarchical data
    try:
        df = pd.read_csv('hierarchical_zbm_summary_20251005_180225.csv')
        print(f"✅ Loaded hierarchical data: {len(df)} records")
    except Exception as e:
        print(f"❌ Error loading hierarchical data: {e}")
        return
    
    # Get unique ZBMs
    zbms = df[df['Level'] == 'ZBM']['ZBM_Code'].unique()
    
    print(f"📊 Found {len(zbms)} ZBMs to create individual reports for")
    
    # Create individual reports for each ZBM
    for i, zbm_code in enumerate(zbms):
        zbm_data = df[df['ZBM_Code'] == zbm_code]
        zbm_name = zbm_data.iloc[0]['ZBM_Name']
        zbm_email = zbm_data.iloc[0]['ZBM_Email']
        
        print(f"📋 Creating report for ZBM {i+1}/{len(zbms)}: {zbm_name} ({zbm_code})")
        
        # Create workbook for this ZBM
        wb = Workbook()
        ws = wb.active
        ws.title = "ZBM_Summary"
        
        # Define styles
        header_font = Font(bold=True, color="FFFFFF")
        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        zbm_font = Font(bold=True, color="000000")
        zbm_fill = PatternFill(start_color="D9E2F3", end_color="D9E2F3", fill_type="solid")
        abm_font = Font(bold=True, color="000000")
        abm_fill = PatternFill(start_color="E7F3FF", end_color="E7F3FF", fill_type="solid")
        tbm_font = Font(color="000000")
        tbm_fill = PatternFill(start_color="F8F9FA", end_color="F8F9FA", fill_type="solid")
        
        border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        center_alignment = Alignment(horizontal='center', vertical='center')
        
        # Write ZBM header
        ws.cell(row=1, column=1, value=f"ZBM Summary Report")
        ws.cell(row=1, column=1).font = Font(bold=True, size=16)
        
        ws.cell(row=2, column=1, value=f"ZBM Name: {zbm_name}")
        ws.cell(row=3, column=1, value=f"ZBM Code: {zbm_code}")
        ws.cell(row=4, column=1, value=f"ZBM Email: {zbm_email}")
        
        # Define headers
        headers = [
            'Level', 'ABM Code', 'ABM Name', 'ABM Email',
            'TBM HQ', 'TBM Email',
            'Unique TBMs', 'Unique HCPs', 'Unique Requests',
            'Requests Raised', 'Request Cancelled/Out of Stock', 'Action Pending at HO',
            'Sent to HUB', 'Pending for Invoicing', 'Pending for Dispatch',
            'Requests Dispatched', 'Delivered', 'Dispatched & In Transit', 'RTO',
            'Incomplete Address', 'Doctor Non Contactable', 'Doctor Refused to Accept', 'Hold Delivery'
        ]
        
        # Write headers
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=6, column=col, value=header)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = center_alignment
            cell.border = border
        
        # Write data
        row = 7
        for _, record in zbm_data.iterrows():
            if record['Level'] == 'ZBM':
                font = zbm_font
                fill = zbm_fill
            elif record['Level'] == 'ABM':
                font = abm_font
                fill = abm_fill
            else:
                font = tbm_font
                fill = tbm_fill
            
            data_row = [
                record['Level'],
                record['ABM_Code'],
                record['ABM_Name'],
                record['ABM_Email'],
                record['TBM_HQ'],
                record['TBM_Email'],
                record['Unique_TBMs'],
                record['Unique_HCPs'],
                record['Unique_Requests'],
                record['Requests_Raised'],
                record['Request_Cancelled_Out_of_Stock'],
                record['Action_Pending_at_HO'],
                record['Sent_to_HUB'],
                record['Pending_for_Invoicing'],
                record['Pending_for_Dispatch'],
                record['Requests_Dispatched'],
                record['Delivered'],
                record['Dispatched_In_Transit'],
                record['RTO'],
                record['Incomplete_Address'],
                record['Doctor_Non_Contactable'],
                record['Doctor_Refused_to_Accept'],
                record['Hold_Delivery']
            ]
            
            for col, value in enumerate(data_row, 1):
                cell = ws.cell(row=row, column=col, value=value)
                cell.font = font
                cell.fill = fill
                cell.alignment = center_alignment
                cell.border = border
            
            row += 1
        
        # Auto-adjust column widths
        for column in ws.columns:
            max_length = 0
            column_letter = column[0].column_letter
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 2, 50)
            ws.column_dimensions[column_letter].width = adjusted_width
        
        # Save individual ZBM report
        safe_name = zbm_name.replace('/', '_').replace('\\', '_').replace(':', '_')[:50]
        output_file = f"ZBM_Report_{zbm_code}_{safe_name}.xlsx"
        wb.save(output_file)
    
    print(f"✅ Successfully created individual ZBM reports")
    print(f"📊 Created {len(zbms)} individual ZBM report files")

if __name__ == "__main__":
    create_formatted_hierarchical_summary()
    print("\n" + "="*60)
    create_individual_zbm_reports()

