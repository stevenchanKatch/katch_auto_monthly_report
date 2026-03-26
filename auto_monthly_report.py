import io
import logging
import os
import zipfile
import pandas as pd
import requests
import azure.functions as func
import json
import calendar

from datetime import datetime
from dateutil.relativedelta import relativedelta
from azure.storage.blob import BlobServiceClient
from openpyxl import load_workbook

CONNECTION_STRING = os.getenv("AzureWebJobsStorage")
CONTAINER_NAME = "monthly-payout-reports"
BLOB_SERVICE_CLIENT = BlobServiceClient.from_connection_string(CONNECTION_STRING)
CONTAINER_CLIENT = BLOB_SERVICE_CLIENT.get_container_client(CONTAINER_NAME)
REPORT_DT = datetime.now() - relativedelta(months=1)
REPORT_M = REPORT_DT.strftime("%b")
REPORT_Y = REPORT_DT.strftime("%Y") 
NEW_REPORT_NAME = f"point monthly report - 2022 Jan to {REPORT_Y} {REPORT_M}.xlsx"
TEMPLATE_DT = datetime.now() - relativedelta(months=2)
TEMPLATE_M = TEMPLATE_DT.strftime("%b") 
TEMPLATE_Y = TEMPLATE_DT.strftime("%Y")
TEMPLATE_NAME = f"point monthly report - 2022 Jan to {TEMPLATE_Y} {TEMPLATE_M}.xlsx"

def download_and_init_report():

    try:
        blob_client = CONTAINER_CLIENT.get_blob_client(TEMPLATE_NAME)

        # 2. Download the blob content to a BytesIO stream
        template_stream = io.BytesIO()
        download_stream = blob_client.download_blob()
        download_stream.readinto(template_stream)
        # Reset stream position to the beginning so Pandas/Openpyxl can read it
        template_stream.seek(0)    
        logging.info(f"✅ Template {TEMPLATE_NAME} downloaded to memory.")

        wb = load_workbook(template_stream, data_only=True)
        ws = wb.active
        ws['B1'] = f"Reporting for points records (As at {REPORT_M} {REPORT_Y})"

        new_report_buffer = io.BytesIO()
        wb.save(new_report_buffer)
        new_report_buffer.seek(0)
        logging.info(f"✅ Successfully prepared this month template for editing in memory: {NEW_REPORT_NAME}")

        return wb,NEW_REPORT_NAME
    
    except Exception as blob_err:
        logging.error(f"❌ Failed to download template: {blob_err}")
        return func.HttpResponse(f"Template Error: {str(blob_err)}", status_code=500)

def edit_report(wb, add_df, deduct_df):
    if "Point report" in wb.sheetnames:
        ws = wb["Point report"]
    else:
        ws = wb.active # Fallback if name is slightly different
    # 1. Calculate totals from add_df and deduct_df
    total_membership_add = add_df['membership'].sum()
    total_merchant_add = add_df['merchant'].sum()
    total_membership_deduct = deduct_df['membership'].sum()
    total_merchant_deduct = deduct_df['merchant'].sum()
    
    # 2. Find the last inputted cell in Column B
    # We loop backwards from the maximum row to find the last non-empty cell
    last_row_b = 0
    for row in range(ws.max_row, 0, -1):
        if ws[f'B{row}'].value is not None:
            last_row_b = row
            break

    # If Column B is empty, start from a reasonable default like row 1
    if last_row_b == 0:
        last_row_b = 1

    start_row = last_row_b + 3

    # 4. Calculate Date Strings
    year_month = REPORT_DT.strftime("%Y %b")
    # Calculate last day of the report month
    last_day = calendar.monthrange(REPORT_DT.year, REPORT_DT.month)[1]
    balance_date_str = f"Balance as at {last_day} {REPORT_DT.strftime('%b %Y')}"

    # 5. Print "Points granted" section
    ws[f'A{start_row}'] = year_month
    ws[f'B{start_row}'] = "Points granted"
    ws[f'B{start_row + 1}'] = "-Membership"
    ws[f'E{start_row + 1}'] = total_membership_add
    ws[f'B{start_row + 2}'] = "-Merchant"
    ws[f'E{start_row + 2}'] = total_merchant_add
    ws[f'E{start_row}'] = total_membership_add + total_merchant_add # Total for points granted

    # 6. Print "Point redeemed" section
    redeem_row = start_row + 4
    ws[f'A{redeem_row}'] = year_month
    ws[f'B{redeem_row}'] = "Point redeemed"
    ws[f'B{redeem_row + 1}'] = "-Membership"
    ws[f'E{redeem_row + 1}'] = -total_membership_deduct
    ws[f'B{redeem_row + 2}'] = "-Merchant"
    ws[f'E{redeem_row + 2}'] = -total_merchant_deduct
    ws[f'E{redeem_row}'] = -(total_membership_deduct + total_merchant_deduct) # Total for points redeemed

    # 7. Print "Balance" section
    balance_row = redeem_row + 4
    ws[f'B{balance_row}'] = balance_date_str
    ws[f'B{balance_row + 1}'] = "-Membership"
    ws[f'E{balance_row + 1}'] = total_membership_add - total_membership_deduct + ws[f'E{last_row_b - 1}'].value 
    ws[f'B{balance_row + 2}'] = "-Merchant"
    ws[f'E{balance_row + 2}'] = total_merchant_add - total_merchant_deduct + ws[f'E{last_row_b}'].value
    logging.info(f"✅ Summary labels added starting from row {start_row}")

    return wb

def monthly_report():
    logging.info("=== monthly_report() Started ===")
    api_url = "https://kclub.azurewebsites.net/api/genDataReport"
    try:
        response = requests.get(api_url)
        response.raise_for_status() # Good practice: Check if the download actually worked
        zip_data = io.BytesIO(response.content)

        # 2. Filter ZIP
        filtered_zip_buffer = io.BytesIO()
        with zipfile.ZipFile(zip_data, 'r') as zin:
            with zipfile.ZipFile(filtered_zip_buffer, 'w') as zout:
                for item in zin.infolist():
                    if item.filename != "PaykoolTransferRecords.xlsx":
                        zout.writestr(item, zin.read(item.filename))
        
        # IMPORTANT: Reset buffer position to the start
        filtered_zip_buffer.seek(0)

        # 3. Naming Logic
        last_month_dt = datetime.now() - relativedelta(months=1)
        month_str = last_month_dt.strftime("%b") 
        year_str = last_month_dt.strftime("%Y")
        
        add_file_name = f"{month_str}_{year_str}-add-point-log.xlsx"
        deduct_file_name = f"{month_str}_{year_str}-deduct-point-log.xlsx"

        with zipfile.ZipFile(filtered_zip_buffer, 'r') as z:
            # Helper to find file case-insensitively
            filenames = {f.lower(): f for f in z.namelist()}
            
            real_add_name = filenames.get(add_file_name.lower())
            real_deduct_name = filenames.get(deduct_file_name.lower())

            if not real_add_name or not real_deduct_name:
                return func.HttpResponse(f"Files not found in ZIP. Looking for: {add_file_name}", status_code=404)
            
            df_add_online = pd.read_excel(z.open(real_add_name), sheet_name="online ticketing" )
            df_add_katch = pd.read_excel(z.open(real_add_name), sheet_name="katch")
            add_df = pd.concat([df_add_online, df_add_katch], ignore_index=True)

            df_deduct_online = pd.read_excel(z.open(real_deduct_name), sheet_name="online ticketing" )
            df_deduct_katch = pd.read_excel(z.open(real_deduct_name), sheet_name="katch")
            deduct_df = pd.concat([df_deduct_online, df_deduct_katch], ignore_index=True)       
            deduct_df['membership'] = deduct_df['membership'].fillna(0).abs()
            deduct_df['merchant'] = deduct_df['merchant'].fillna(0).abs()

        wb, new_report_name = download_and_init_report() # Get the template and prepare the new report in memory
        wb = edit_report(wb, add_df, deduct_df) # Edit the report in memory with the new data

        upload_buffer = io.BytesIO()
        wb.save(upload_buffer)
        upload_buffer.seek(0)

        new_blob_client = CONTAINER_CLIENT.get_blob_client(new_report_name)
        new_blob_client.upload_blob(upload_buffer, overwrite=True)

        zip_filename = f"katch_monthly_reports_{month_str}_{year_str}.zip"
        final_zip_buffer = io.BytesIO()
        
        with zipfile.ZipFile(final_zip_buffer, 'w') as zout:
            # A. Add the filtered files from the original ZIP
            # We read from filtered_zip_buffer which already excludes Paykool
            filtered_zip_buffer.seek(0)
            with zipfile.ZipFile(filtered_zip_buffer, 'r') as zin:
                for item in zin.infolist():
                    # Double-check: Ensure we don't include the old template name 
                    # if it happened to be in the original source ZIP
                    if item.filename != TEMPLATE_NAME:
                        zout.writestr(item, zin.read(item.filename))
            
            # B. Add the NEWLY generated Workbook
            report_buffer = io.BytesIO()
            wb.save(report_buffer)
            report_buffer.seek(0)
            zout.writestr(new_report_name, report_buffer.read())

        final_zip_buffer.seek(0)
        
        new_blob_client = CONTAINER_CLIENT.get_blob_client(zip_filename)
        new_blob_client.upload_blob(final_zip_buffer, overwrite=True)
        logging.info(f"🎁 Final ZIP created containing {zip_filename}")
        
        return func.HttpResponse(
                    final_zip_buffer.getvalue(),
                    mimetype="application/zip",
                    headers={
                        "Content-Disposition": f"attachment; filename={zip_filename}"
                    },
                    status_code=200
                )

    except Exception as e:
        return func.HttpResponse(f"Error processing Excels: {str(e)}", status_code=500)