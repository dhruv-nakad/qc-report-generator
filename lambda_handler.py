import json
import os
from datetime import datetime
from pathlib import Path
import boto3
from io import BytesIO

from qc_report_generator import build_qc_report, apply_formatting, compute_flag_counts
import pandas as pd
import numpy as np

# Initialize S3 client
s3_client = boto3.client('s3')
S3_BUCKET_NAME = 'qsync-report-generator'

# Constants from main script
RCA_WRONG_MATCHES_SHEET = "RCA Wrong Matches"
RCA_WRONG_MATCHES_NOTE = (
    "Wrong matches: orphan partner paid GRNs whose invoice numbers "
    "match exactly with own invoice numbers (after sanitization)."
)


def lambda_handler(event, context):
    """
    AWS Lambda handler for QC Report Generator
    
    Event structure:
    {
        "db_name": "base_data_db",
        "client_ids": [1, 2, 3],  # Optional
        "customers_all": ["ZEPTO", "INSTAMART"],  # Optional
        "customers_by_client": {9: ["ZEPTO"], 14: ["INSTAMART"]}  # Optional
    }
    """
    try:
        # Parse input parameters
        db_name = event.get('db_name', 'base_data_db')
        client_ids = event.get('client_ids', None)
        customers_all = event.get('customers_all', [])
        customers_by_client = event.get('customers_by_client', {})
        
        print(f"Starting QC Report generation for db: {db_name}")
        print(f"Client IDs: {client_ids}")
        print(f"Customers: {customers_all}")
        
        # Generate report data
        df_status_report, df_platform_report, df_funnel_report, df_gst_report, df_rca_wrong_matches, platforms = build_qc_report(
            db_name,
            client_ids=client_ids,
            customers_all=customers_all,
            customers_by_client=customers_by_client,
        )
        
        # Prepare timestamp and file paths
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        timestamp_human = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        date_folder = datetime.now().strftime("%d-%b-%Y")  # e.g., 16-Feb-2026
        
        # File name in S3
        file_name = f"QC_report_{timestamp}.xlsx"
        s3_key = f"{date_folder}/{file_name}"
        
        # Calculate delta columns (simplified - no historical data in Lambda)
        status_percent_cols = [
            "Overdue %",
            "30+D No GRN %",
            "Short GRN Invoice %",
            "Paid %",
            "% Rejected Invoices",
        ]
        
        # Add empty delta columns
        for col in status_percent_cols:
            if col in df_status_report.columns:
                df_status_report[f"{col} Delta"] = np.nan
        
        platform_percent_cols = [
            "Overdue %",
            "30+D No GRN %",
            "Short GRN Invoice %",
            "Paid %",
            "% Rejected Invoices",
        ]
        
        for col in platform_percent_cols:
            if col in df_platform_report.columns:
                df_platform_report[f"{col} Delta"] = np.nan
        
        # Recalculate flags after adding delta columns
        if df_status_report is not None and not df_status_report.empty:
            red_flags, yellow_flags = compute_flag_counts(df_status_report)
            df_status_report["# Red Flags"] = red_flags
            df_status_report["# Yellow Flags"] = yellow_flags
            df_status_report = df_status_report.sort_values(
                by=["# Red Flags", "# Yellow Flags", "Client ID"],
                ascending=[False, False, True],
            )
        
        if df_platform_report is not None and not df_platform_report.empty:
            red_flags_platform, yellow_flags_platform = compute_flag_counts(df_platform_report)
            df_platform_report["# Red Flags"] = red_flags_platform
            df_platform_report["# Yellow Flags"] = yellow_flags_platform
            df_platform_report = df_platform_report.sort_values(
                by=["# Red Flags", "# Yellow Flags", "Client ID", "Platform"],
                ascending=[False, False, True, True],
            )
        
        last_updated_label = f"Last Updated At: {timestamp_human}"
        
        # Create Excel file in memory
        output = BytesIO()
        
        with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
            # Status Report
            df_status_report.to_excel(
                writer, sheet_name="Status report", index=False, startrow=1
            )
            writer.sheets["Status report"].write(0, 0, last_updated_label)
            apply_formatting(writer, df_status_report, "Status report", header_row=1)
            
            # Platform Report
            if df_platform_report is not None and not df_platform_report.empty:
                df_platform_report.to_excel(
                    writer, sheet_name="Platform report", index=False, startrow=1
                )
                writer.sheets["Platform report"].write(0, 0, last_updated_label)
                apply_formatting(writer, df_platform_report, "Platform report", header_row=1)
            else:
                pd.DataFrame().to_excel(
                    writer, sheet_name="Platform report", index=False, startrow=1
                )
                writer.sheets["Platform report"].write(0, 0, last_updated_label)
            
            # Funnel Data
            if df_funnel_report is not None and not df_funnel_report.empty:
                df_funnel_report.to_excel(
                    writer, sheet_name="Funnel Data", index=False, startrow=1
                )
                writer.sheets["Funnel Data"].write(0, 0, last_updated_label)
                apply_formatting(writer, df_funnel_report, "Funnel Data", header_row=1)
            else:
                pd.DataFrame().to_excel(
                    writer, sheet_name="Funnel Data", index=False, startrow=1
                )
                writer.sheets["Funnel Data"].write(0, 0, last_updated_label)
            
            # E-invoice Reports
            if df_gst_report is not None and not df_gst_report.empty:
                df_gst_report.to_excel(
                    writer, sheet_name="e-invoice reports", index=False, startrow=1
                )
                writer.sheets["e-invoice reports"].write(0, 0, last_updated_label)
                apply_formatting(writer, df_gst_report, "e-invoice reports", header_row=1)
            else:
                pd.DataFrame().to_excel(
                    writer, sheet_name="e-invoice reports", index=False, startrow=1
                )
                writer.sheets["e-invoice reports"].write(0, 0, last_updated_label)
            
            # RCA Wrong Matches
            if df_rca_wrong_matches is not None and not df_rca_wrong_matches.empty:
                df_rca_wrong_matches.to_excel(
                    writer, sheet_name=RCA_WRONG_MATCHES_SHEET, index=False, startrow=1
                )
                writer.sheets[RCA_WRONG_MATCHES_SHEET].write(0, 0, last_updated_label)
                writer.sheets[RCA_WRONG_MATCHES_SHEET].write(0, 1, RCA_WRONG_MATCHES_NOTE)
                apply_formatting(writer, df_rca_wrong_matches, RCA_WRONG_MATCHES_SHEET, header_row=1)
            else:
                pd.DataFrame().to_excel(
                    writer, sheet_name=RCA_WRONG_MATCHES_SHEET, index=False, startrow=1
                )
                writer.sheets[RCA_WRONG_MATCHES_SHEET].write(0, 0, last_updated_label)
                writer.sheets[RCA_WRONG_MATCHES_SHEET].write(0, 1, RCA_WRONG_MATCHES_NOTE)
        
        # Upload to S3
        output.seek(0)
        s3_client.put_object(
            Bucket=S3_BUCKET_NAME,
            Key=s3_key,
            Body=output.getvalue(),
            ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
        
        print(f"Report uploaded to S3: s3://{S3_BUCKET_NAME}/{s3_key}")
        
        return {
            'statusCode': 200,
            'body': json.dumps({
                'message': 'QC Report generated successfully',
                's3_bucket': S3_BUCKET_NAME,
                's3_key': s3_key,
                's3_url': f"s3://{S3_BUCKET_NAME}/{s3_key}",
                'timestamp': timestamp_human
            })
        }
        
    except Exception as e:
        print(f"Error generating report: {str(e)}")
        import traceback
        traceback.print_exc()
        
        return {
            'statusCode': 500,
            'body': json.dumps({
                'message': 'Error generating QC Report',
                'error': str(e)
            })
        }
