import pandas as pd
import numpy as np
from datetime import datetime
import os
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

def create_all_zbm_reports():
    """
    Create individual ZBM summary reports for ALL ZBMs following the exact structure from the image
    """
    
    print("🔄 Creating Individual ZBM Reports for ALL ZBMs...")
    
    # Create reports folder
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    reports_folder = f"ZBM_Reports_{timestamp}"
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
            
            # Create summary data following the exact structure from image
            summary_data = []
            
            for _, abm_row in abms.iterrows():
                abm_code = abm_row['ABM Terr Code']
                abm_name = abm_row['ABM Name']
                abm_email = abm_row['ABM EMAIL_ID']
                
                abm_data = zbm_data[zbm_data['ABM Terr Code'] == abm_code]
                
                # Calculate metrics following the exact structure from image
                
                # Basic counts
                unique_tbms = abm_data['TBM EMAIL_ID'].nunique()
                unique_hcps = abm_data['Doctor: Customer Code'].nunique()
                unique_requests = abm_data['Assigned Request Ids'].nunique()
                
                # HO Section (A + B + C)
                # A: Request Cancelled / Out of Stock
                request_cancelled_out_of_stock = abm_data[abm_data['Final Answer'].isin(['Out of stock', 'On hold', 'Not permitted'])]['Assigned Request Ids'].nunique()
                
                # B: Action pending / In Process At HO
                action_pending_at_ho = abm_data[abm_data['Final Answer'].isin(['Request Raised', 'Action pending / In Process'])]['Assigned Request Ids'].nunique()
                
                # HUB Section (D + E + F)
                # D: Pending for Invoicing
                pending_for_invoicing = abm_data[abm_data['Final Answer'].isin(['Action pending / In Process'])]['Assigned Request Ids'].nunique()
                
                # E: Pending for Dispatch
                pending_for_dispatch = abm_data[abm_data['Final Answer'].isin(['Dispatch Pending'])]['Assigned Request Ids'].nunique()
                
                # Delivery Status (G + H + I)
                # G: Delivered
                delivered = abm_data[abm_data['Final Answer'].isin(['Delivered'])]['Assigned Request Ids'].nunique()
                
                # H: Dispatched & In Transit
                dispatched_in_transit = abm_data[abm_data['Final Answer'].isin(['Dispatched & In Transit'])]['Assigned Request Ids'].nunique()
                
                # I: RTO
                rto = abm_data[abm_data['Final Answer'].isin(['RTO'])]['Assigned Request Ids'].nunique()
                
                # Calculated fields following the formulas from image
                # F = G + H + I (Requests Dispatched)
                requests_dispatched = delivered + dispatched_in_transit + rto
                
                # C = D + E + F (Sent to HUB)
                sent_to_hub = pending_for_invoicing + pending_for_dispatch + requests_dispatched
                
                # A + B + C (Requests Raised)
                requests_raised = request_cancelled_out_of_stock + action_pending_at_ho + sent_to_hub
                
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
                    'RTO (I)': rto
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
                'RTO (I)': summary_df['RTO (I)'].sum()
            }
            
            summary_df = pd.concat([summary_df, pd.DataFrame([total_row])], ignore_index=True)
            
            # Create Excel file with exact formatting from image
            wb = Workbook()
            ws = wb.active
            ws.title = "ZBM_Summary"
            
            # Define styles to match the image
            header_font = Font(bold=True, color="000000")
            header_fill_yellow = PatternFill(start_color="FFFF99", end_color="FFFF99", fill_type="solid")  # Light yellow
            header_fill_blue = PatternFill(start_color="ADD8E6", end_color="ADD8E6", fill_type="solid")    # Light blue
            data_font = Font(color="000000")
            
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
            
            # Create the multi-level header structure from the image
            # Row 3: Top level headers
            ws.cell(row=3, column=1, value="unique count of (Assigned Request Ids)").font = header_font
            ws.cell(row=3, column=1).fill = header_fill_yellow
            ws.cell(row=3, column=1).border = border
            
            ws.cell(row=3, column=2, value="unique count of (Request Status)- Out Of Stock + On hold+not permitted").font = header_font
            ws.cell(row=3, column=2).fill = header_fill_yellow
            ws.cell(row=3, column=2).border = border
            
            ws.cell(row=3, column=3, value="unique count of (Request Status)- Request Raised").font = header_font
            ws.cell(row=3, column=3).fill = header_fill_yellow
            ws.cell(row=3, column=3).border = border
            
            ws.cell(row=3, column=4, value="unique count of (Request Status)-Delivered, Return, Action pending / In Process, Dispatched & In Transit, Dispatch Pending").font = header_font
            ws.cell(row=3, column=4).fill = header_fill_yellow
            ws.cell(row=3, column=4).border = border
            
            # HO section
            ws.merge_cells('E3:G3')
            ws.cell(row=3, column=5, value="HO").font = header_font
            ws.cell(row=3, column=5).fill = header_fill_yellow
            ws.cell(row=3, column=5).border = border
            ws.cell(row=3, column=5).alignment = center_alignment
            
            # HUB section
            ws.merge_cells('H3:J3')
            ws.cell(row=3, column=8, value="HUB").font = header_font
            ws.cell(row=3, column=8).fill = header_fill_yellow
            ws.cell(row=3, column=8).border = border
            ws.cell(row=3, column=8).alignment = center_alignment
            
            # Delivery Status section
            ws.merge_cells('K3:M3')
            ws.cell(row=3, column=11, value="Delivery Status").font = header_font
            ws.cell(row=3, column=11).fill = header_fill_yellow
            ws.cell(row=3, column=11).border = border
            ws.cell(row=3, column=11).alignment = center_alignment
            
            # Row 4: Second level headers
            ws.cell(row=4, column=1, value="# Requests Raised (A+B+C)").font = header_font
            ws.cell(row=4, column=1).fill = header_fill_blue
            ws.cell(row=4, column=1).border = border
            
            ws.cell(row=4, column=2, value="Request Cancelled / Out of Stock (A)").font = header_font
            ws.cell(row=4, column=2).fill = header_fill_blue
            ws.cell(row=4, column=2).border = border
            
            ws.cell(row=4, column=3, value="Action pending / In Process At HO (B)").font = header_font
            ws.cell(row=4, column=3).fill = header_fill_blue
            ws.cell(row=4, column=3).border = border
            
            ws.cell(row=4, column=4, value="Sent to HUB (C) (D+E+F)").font = header_font
            ws.cell(row=4, column=4).fill = header_fill_blue
            ws.cell(row=4, column=4).border = border
            
            # HO sub-headers
            ws.cell(row=4, column=5, value="Request Cancelled / Out of Stock (A)").font = header_font
            ws.cell(row=4, column=5).fill = header_fill_blue
            ws.cell(row=4, column=5).border = border
            
            ws.cell(row=4, column=6, value="Action pending / In Process At HO (B)").font = header_font
            ws.cell(row=4, column=6).fill = header_fill_blue
            ws.cell(row=4, column=6).border = border
            
            ws.cell(row=4, column=7, value="Sent to HUB (C) (D+E+F)").font = header_font
            ws.cell(row=4, column=7).fill = header_fill_blue
            ws.cell(row=4, column=7).border = border
            
            # HUB sub-headers
            ws.cell(row=4, column=8, value="Pending for Invoicing (D)").font = header_font
            ws.cell(row=4, column=8).fill = header_fill_blue
            ws.cell(row=4, column=8).border = border
            
            ws.cell(row=4, column=9, value="Pending for Dispatch (E)").font = header_font
            ws.cell(row=4, column=9).fill = header_fill_blue
            ws.cell(row=4, column=9).border = border
            
            ws.cell(row=4, column=10, value="# Requests Dispatched (F) (G+H+I)").font = header_font
            ws.cell(row=4, column=10).fill = header_fill_blue
            ws.cell(row=4, column=10).border = border
            
            # Delivery Status sub-headers
            ws.cell(row=4, column=11, value="Delivered (G)").font = header_font
            ws.cell(row=4, column=11).fill = header_fill_blue
            ws.cell(row=4, column=11).border = border
            
            ws.cell(row=4, column=12, value="Dispatched & In Transit (H)").font = header_font
            ws.cell(row=4, column=12).fill = header_fill_blue
            ws.cell(row=4, column=12).border = border
            
            ws.cell(row=4, column=13, value="RTO (I)").font = header_font
            ws.cell(row=4, column=13).fill = header_fill_blue
            ws.cell(row=4, column=13).border = border
            
            # Write data rows
            for i, row_data in summary_df.iterrows():
                row_num = 5 + i
                
                ws.cell(row=row_num, column=1, value=row_data['Requests Raised (A+B+C)']).border = border
                ws.cell(row=row_num, column=2, value=row_data['Request Cancelled / Out of Stock (A)']).border = border
                ws.cell(row=row_num, column=3, value=row_data['Action pending / In Process At HO (B)']).border = border
                ws.cell(row=row_num, column=4, value=row_data['Sent to HUB (C) (D+E+F)']).border = border
                ws.cell(row=row_num, column=5, value=row_data['Request Cancelled / Out of Stock (A)']).border = border
                ws.cell(row=row_num, column=6, value=row_data['Action pending / In Process At HO (B)']).border = border
                ws.cell(row=row_num, column=7, value=row_data['Sent to HUB (C) (D+E+F)']).border = border
                ws.cell(row=row_num, column=8, value=row_data['Pending for Invoicing (D)']).border = border
                ws.cell(row=row_num, column=9, value=row_data['Pending for Dispatch (E)']).border = border
                ws.cell(row=row_num, column=10, value=row_data['Requests Dispatched (F) (G+H+I)']).border = border
                ws.cell(row=row_num, column=11, value=row_data['Delivered (G)']).border = border
                ws.cell(row=row_num, column=12, value=row_data['Dispatched & In Transit (H)']).border = border
                ws.cell(row=row_num, column=13, value=row_data['RTO (I)']).border = border
            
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
            safe_name = zbm_name.replace('/', '_').replace('\\', '_').replace(':', '_')[:30]
            output_file = os.path.join(reports_folder, f"ZBM_Summary_{zbm_code}_{safe_name}.xlsx")
            wb.save(output_file)
            
            print(f"✅ Created: {output_file}")
            successful_reports += 1
            
        except Exception as e:
            print(f"❌ Error creating report for ZBM {zbm_code}: {e}")
            failed_reports += 1
            continue
    
    print(f"\n🎉 ZBM Reports Generation Complete!")
    print(f"📊 Summary:")
    print(f"   - Total ZBMs processed: {len(zbms)}")
    print(f"   - Successful reports: {successful_reports}")
    print(f"   - Failed reports: {failed_reports}")
    print(f"   - Reports folder: {reports_folder}")
    
    return reports_folder

if __name__ == "__main__":
    create_all_zbm_reports()
