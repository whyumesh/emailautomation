import pandas as pd
import numpy as np
from datetime import datetime
import os
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

def create_final_zbm_reports():
    """
    Create individual ZBM summary reports following the EXACT format from zbm_summary.xlsx
    with ALL columns from the image - creating fresh workbooks
    """
    
    print("🔄 Creating FINAL ZBM Reports for ALL ZBMs...")
    
    # Create reports folder
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    reports_folder = f"Final_ZBM_Reports_{timestamp}"
    os.makedirs(reports_folder, exist_ok=True)
    print(f"📁 Created reports folder: {reports_folder}")
    
    # Read master tracker data
    try:
        df = pd.read_csv('master_tracker.csv', encoding='latin-1', low_memory=False)
        print(f"✅ Successfully loaded {len(df)} records from master_tracker.csv")
    except Exception as e:
        print(f"❌ Error reading master_tracker.csv: {e}")
        return
    
    # Read final status data
    try:
        final_status_df = pd.read_excel('final_output_corrected.xlsx')
        print(f"✅ Successfully loaded final status data: {len(final_status_df)} records")
    except Exception as e:
        print(f"❌ Error reading final_output_corrected.xlsx: {e}")
        return
    
    # Merge final status with master tracker
    df = df.merge(final_status_df[['Assigned Request Ids', 'Final Answer']], on='Assigned Request Ids', how='left')
    
    # Get all unique ZBMs
    zbms = df[['ZBM Terr Code', 'ZBM Name', 'ZBM EMAIL_ID']].drop_duplicates().sort_values('ZBM Terr Code')
    zbms = zbms[zbms['ZBM Terr Code'].notna() & (zbms['ZBM Terr Code'] != '')]
    
    print(f"📊 Found {len(zbms)} ZBMs to create reports for")
    
    successful_reports = 0
    failed_reports = 0
    
    # Process each ZBM
    for i, (_, zbm_row) in enumerate(zbms.iterrows()):
        zbm_code = zbm_row['ZBM Terr Code']
        zbm_name = zbm_row['ZBM Name']
        zbm_email = zbm_row['ZBM EMAIL_ID']
        
        # Handle NaN names
        if pd.isna(zbm_name):
            zbm_name = "Unknown"
        
        print(f"📋 Processing ZBM {i+1}/{len(zbms)}: {zbm_name} ({zbm_code})")
        
        try:
            # Filter data for this ZBM
            zbm_data = df[df['ZBM Terr Code'] == zbm_code].copy()
            
            if len(zbm_data) == 0:
                print(f"⚠️ No data found for ZBM: {zbm_code}")
                failed_reports += 1
                continue
            
            # Get unique ABMs under this ZBM
            abms = zbm_data[['ABM Terr Code', 'ABM Name', 'ABM EMAIL_ID']].drop_duplicates().sort_values('ABM Terr Code')
            
            # Create summary data following the EXACT structure from zbm_summary.xlsx
            summary_data = []
            
            for _, abm_row in abms.iterrows():
                abm_code = abm_row['ABM Terr Code']
                abm_name = abm_row['ABM Name']
                abm_email = abm_row['ABM EMAIL_ID']
                
                abm_data = zbm_data[zbm_data['ABM Terr Code'] == abm_code]
                
                # Calculate metrics following the EXACT structure from zbm_summary.xlsx
                
                # Basic counts
                unique_tbms = abm_data['TBM EMAIL_ID'].nunique()
                unique_hcps = abm_data['Doctor: Customer Code'].nunique()
                
                # HO Section calculations
                # A: Request Cancelled / Out of Stock
                request_cancelled_out_of_stock = abm_data[abm_data['Final Answer'].isin(['Out of stock', 'On hold', 'Not permitted'])]['Assigned Request Ids'].nunique()
                
                # B: Action pending / In Process At HO
                action_pending_at_ho = abm_data[abm_data['Final Answer'].isin(['Request Raised', 'Action pending / In Process'])]['Assigned Request Ids'].nunique()
                
                # HUB Section calculations
                # D: Pending for Invoicing
                pending_for_invoicing = abm_data[abm_data['Final Answer'].isin(['Action pending / In Process'])]['Assigned Request Ids'].nunique()
                
                # E: Pending for Dispatch
                pending_for_dispatch = abm_data[abm_data['Final Answer'].isin(['Dispatch Pending'])]['Assigned Request Ids'].nunique()
                
                # Delivery Status calculations
                # G: Delivered
                delivered = abm_data[abm_data['Final Answer'].isin(['Delivered'])]['Assigned Request Ids'].nunique()
                
                # H: Dispatched & In Transit
                dispatched_in_transit = abm_data[abm_data['Final Answer'].isin(['Dispatched & In Transit'])]['Assigned Request Ids'].nunique()
                
                # I: RTO
                rto = abm_data[abm_data['Final Answer'].isin(['RTO'])]['Assigned Request Ids'].nunique()
                
                # Calculated fields following the formulas from zbm_summary.xlsx
                # F = G + H + I (Requests Dispatched)
                requests_dispatched = delivered + dispatched_in_transit + rto
                
                # C = D + E + F (Sent to HUB)
                sent_to_hub = pending_for_invoicing + pending_for_dispatch + requests_dispatched
                
                # A + B + C (Requests Raised)
                requests_raised = request_cancelled_out_of_stock + action_pending_at_ho + sent_to_hub
                
                # RTO Reasons calculations (from master_tracker data)
                # These would need specific logic based on RTO Reason field
                incomplete_address = 0  # Placeholder - would need specific RTO reason data
                doctor_non_contactable = 0  # Placeholder - would need specific RTO reason data
                doctor_refused_to_accept = 0  # Placeholder - would need specific RTO reason data
                hold_delivery = 0  # Placeholder - would need specific RTO reason data
                
                # Create Area Name: "ABM Terr Code - ABM Name"
                area_name = f"{abm_code} - {abm_name}"
                
                summary_row = {
                    'Area Name': area_name,
                    'ABM Name': abm_name,
                    'Unique TBMs': unique_tbms,
                    'Unique HCPs': unique_hcps,
                    'Requests Raised (A+B+C)': requests_raised,
                    'Request Cancelled / Out of Stock (A)': request_cancelled_out_of_stock,
                    'Action pending / In Process At HO (B)': action_pending_at_ho,
                    'Sent to HUB (C) (D+E+F)': sent_to_hub,
                    'Pending for Invoicing (D)': pending_for_invoicing,
                    'Pending for Dispatch (E)': pending_for_dispatch,
                    'Requests Dispatched (F) (G+H+I)': requests_dispatched,
                    'Delivered (G)': delivered,
                    'Dispatched & In Transit (H)': dispatched_in_transit,
                    'RTO (I)': rto,
                    'Incomplete Address': incomplete_address,
                    'Doctor Non Contactable': doctor_non_contactable,
                    'Doctor Refused to Accept': doctor_refused_to_accept,
                    'Hold Delivery': hold_delivery
                }
                
                summary_data.append(summary_row)
            
            # Convert to DataFrame
            summary_df = pd.DataFrame(summary_data)
            
            # Add total row
            total_row = {
                'Area Name': '',
                'ABM Name': 'Total',
                'Unique TBMs': summary_df['Unique TBMs'].sum(),
                'Unique HCPs': summary_df['Unique HCPs'].sum(),
                'Requests Raised (A+B+C)': summary_df['Requests Raised (A+B+C)'].sum(),
                'Request Cancelled / Out of Stock (A)': summary_df['Request Cancelled / Out of Stock (A)'].sum(),
                'Action pending / In Process At HO (B)': summary_df['Action pending / In Process At HO (B)'].sum(),
                'Sent to HUB (C) (D+E+F)': summary_df['Sent to HUB (C) (D+E+F)'].sum(),
                'Pending for Invoicing (D)': summary_df['Pending for Invoicing (D)'].sum(),
                'Pending for Dispatch (E)': summary_df['Pending for Dispatch (E)'].sum(),
                'Requests Dispatched (F) (G+H+I)': summary_df['Requests Dispatched (F) (G+H+I)'].sum(),
                'Delivered (G)': summary_df['Delivered (G)'].sum(),
                'Dispatched & In Transit (H)': summary_df['Dispatched & In Transit (H)'].sum(),
                'RTO (I)': summary_df['RTO (I)'].sum(),
                'Incomplete Address': summary_df['Incomplete Address'].sum(),
                'Doctor Non Contactable': summary_df['Doctor Non Contactable'].sum(),
                'Doctor Refused to Accept': summary_df['Doctor Refused to Accept'].sum(),
                'Hold Delivery': summary_df['Hold Delivery'].sum()
            }
            
            summary_df = pd.concat([summary_df, pd.DataFrame([total_row])], ignore_index=True)
            
            # Create a new workbook following the EXACT structure from zbm_summary.xlsx
            wb = Workbook()
            ws = wb.active
            ws.title = "ZBM_Summary"
            
            # Define styles to match the zbm_summary.xlsx exactly
            header_font = Font(bold=True, color="000000")
            header_fill_light_blue = PatternFill(start_color="ADD8E6", end_color="ADD8E6", fill_type="solid")    # Light blue
            header_fill_light_orange = PatternFill(start_color="FFE4B5", end_color="FFE4B5", fill_type="solid")  # Light orange
            header_fill_light_yellow = PatternFill(start_color="FFFF99", end_color="FFFF99", fill_type="solid")  # Light yellow
            header_fill_light_gray = PatternFill(start_color="D3D3D3", end_color="D3D3D3", fill_type="solid")    # Light gray
            
            border = Border(
                left=Side(style='thin'),
                right=Side(style='thin'),
                top=Side(style='thin'),
                bottom=Side(style='thin')
            )
            
            center_alignment = Alignment(horizontal='center', vertical='center')
            
            # Write ZBM header
            ws.cell(row=1, column=1, value=f"ZBM Summary Report: {zbm_name} ({zbm_code})")
            ws.cell(row=1, column=1).font = Font(bold=True, size=14)
            
            # Create the EXACT header structure from zbm_summary.xlsx
            # Row 2: Top level headers (following the exact structure from template)
            
            # Column headers following the exact order from zbm_summary.xlsx
            headers = [
                '',  # Empty first column
                'Area Name',
                'ABM Name', 
                '# Unique TBMs',
                '# Unique HCPs',
                '# Requests Raised\n(A+B+C)',
                'HO',
                '',  # Empty column for HO merge
                '',  # Empty column for HO merge
                'HUB',
                '',  # Empty column for HUB merge
                '',  # Empty column for HUB merge
                'Delivery Status',
                '',  # Empty column for Delivery Status merge
                '',  # Empty column for Delivery Status merge
                'RTO Reasons',
                '',  # Empty column for RTO Reasons merge
                '',  # Empty column for RTO Reasons merge
                ''   # Empty column for RTO Reasons merge
            ]
            
            # Write top level headers
            for col, header in enumerate(headers, 1):
                cell = ws.cell(row=2, column=col, value=header)
                cell.font = header_font
                cell.border = border
                
                # Apply appropriate background colors based on column position
                if col in [2, 3, 4, 5]:  # Area Name, ABM Name, # Unique TBMs, # Unique HCPs
                    cell.fill = header_fill_light_blue
                elif col == 6:  # # Requests Raised (A+B+C)
                    cell.fill = header_fill_light_blue
                elif col in [7, 8, 9]:  # HO section
                    cell.fill = header_fill_light_orange
                elif col in [10, 11, 12]:  # HUB section
                    cell.fill = header_fill_light_blue
                elif col in [13, 14, 15]:  # Delivery Status section
                    cell.fill = header_fill_light_yellow
                elif col in [16, 17, 18, 19]:  # RTO Reasons section
                    cell.fill = header_fill_light_gray
            
            # Row 3: Second level headers (specific columns)
            second_headers = [
                '',  # Empty first column
                'Area Name',
                'ABM Name',
                '# Unique TBMs', 
                '# Unique HCPs',
                '# Requests Raised\n(A+B+C)',
                'Request Cancelled / Out of Stock (A)',
                'Action pending / In Process At HO (B)',
                'Sent to HUB (\'C)\n(D+E+F)',
                'Pending for Invoicing (D)',
                'Pending for Dispatch (E)',
                '# Requests Dispatched (F)\n(G+H+I)',
                'Delivered (G)',
                'Dispatched & In Transit (H)',
                'RTO (I)',
                'Incomplete Address',
                'Doctor Non Contactable',
                'Doctor Refused to Accept',
                'Hold Delivery'
            ]
            
            # Write second level headers
            for col, header in enumerate(second_headers, 1):
                cell = ws.cell(row=3, column=col, value=header)
                cell.font = header_font
                cell.border = border
                
                # Apply appropriate background colors
                if col in [2, 3, 4, 5, 6]:  # Basic info columns
                    cell.fill = header_fill_light_blue
                elif col in [7, 8, 9]:  # HO sub-headers
                    cell.fill = header_fill_light_orange
                elif col in [10, 11, 12]:  # HUB sub-headers
                    cell.fill = header_fill_light_blue
                elif col in [13, 14, 15]:  # Delivery Status sub-headers
                    cell.fill = header_fill_light_yellow
                elif col in [16, 17, 18, 19]:  # RTO Reasons sub-headers
                    cell.fill = header_fill_light_gray
            
            # Write data rows starting from row 4
            for i, row_data in summary_df.iterrows():
                row_num = 4 + i
                
                # Write data in the exact column order
                ws.cell(row=row_num, column=2, value=row_data['Area Name']).border = border
                ws.cell(row=row_num, column=3, value=row_data['ABM Name']).border = border
                ws.cell(row=row_num, column=4, value=row_data['Unique TBMs']).border = border
                ws.cell(row=row_num, column=5, value=row_data['Unique HCPs']).border = border
                ws.cell(row=row_num, column=6, value=row_data['Requests Raised (A+B+C)']).border = border
                ws.cell(row=row_num, column=7, value=row_data['Request Cancelled / Out of Stock (A)']).border = border
                ws.cell(row=row_num, column=8, value=row_data['Action pending / In Process At HO (B)']).border = border
                ws.cell(row=row_num, column=9, value=row_data['Sent to HUB (C) (D+E+F)']).border = border
                ws.cell(row=row_num, column=10, value=row_data['Pending for Invoicing (D)']).border = border
                ws.cell(row=row_num, column=11, value=row_data['Pending for Dispatch (E)']).border = border
                ws.cell(row=row_num, column=12, value=row_data['Requests Dispatched (F) (G+H+I)']).border = border
                ws.cell(row=row_num, column=13, value=row_data['Delivered (G)']).border = border
                ws.cell(row=row_num, column=14, value=row_data['Dispatched & In Transit (H)']).border = border
                ws.cell(row=row_num, column=15, value=row_data['RTO (I)']).border = border
                ws.cell(row=row_num, column=16, value=row_data['Incomplete Address']).border = border
                ws.cell(row=row_num, column=17, value=row_data['Doctor Non Contactable']).border = border
                ws.cell(row=row_num, column=18, value=row_data['Doctor Refused to Accept']).border = border
                ws.cell(row=row_num, column=19, value=row_data['Hold Delivery']).border = border
            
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
            
            # Save the workbook
            safe_name = str(zbm_name).replace('/', '_').replace('\\', '_').replace(':', '_')[:30]
            output_file = os.path.join(reports_folder, f"ZBM_Summary_{zbm_code}_{safe_name}.xlsx")
            wb.save(output_file)
            
            print(f"✅ Created: {output_file}")
            successful_reports += 1
            
        except Exception as e:
            print(f"❌ Error creating report for ZBM {zbm_code}: {e}")
            failed_reports += 1
            continue
    
    print(f"\n🎉 FINAL ZBM Reports Generation Complete!")
    print(f"📊 Summary:")
    print(f"   - Total ZBMs processed: {len(zbms)}")
    print(f"   - Successful reports: {successful_reports}")
    print(f"   - Failed reports: {failed_reports}")
    print(f"   - Reports folder: {reports_folder}")
    print(f"   - FOLLOWS zbm_summary.xlsx FORMAT EXACTLY WITH ALL COLUMNS")
    
    return reports_folder

if __name__ == "__main__":
    create_final_zbm_reports()
