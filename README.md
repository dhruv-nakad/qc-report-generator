# QC Report Generator

Automated Quality Control Report Generator for invoice and GRN (Goods Receipt Note) data analysis. Generates comprehensive Excel reports with metrics, conditional formatting, and uploads to AWS S3.

## Features

- **Invoice Quality Metrics**: Tracks orphan GRNs, overdue invoices, duplicates, and more
- **Multi-sheet Reports**: Status, Platform, Funnel, and E-invoice reports
- **Automated Flagging**: Red/yellow flags for critical and warning conditions
- **AWS Lambda Ready**: Serverless deployment with S3 integration
- **Date-organized Storage**: Automatically organizes reports by date in S3

## Metrics Tracked

- **Orphan Paid GRNs**: Partner GRNs marked paid but not linked to e-invoices
- **Overdue Invoices**: Unpaid invoices past due date
- **No GRN Invoices**: E-invoices without matching GRNs (30+ days old)
- **Short GRN**: GRNs with amounts less than invoice amounts
- **Duplicate Invoices**: Multiple invoices with same reference number
- **Rejected Invoices**: Platform-rejected invoices
- **Wrong Matches**: Mismatched invoice numbers after sanitization

## Project Structure

```
qc-report-generator/
├── qc_report_generator.py    # Main report generation logic
├── lambda_handler.py          # AWS Lambda entry point
├── db_utils.py               # Database utilities
├── requirements.txt          # Python dependencies
├── .env                      # Environment variables (local only)
├── .gitignore               # Git ignore rules
└── README.md                # This file
```

## Local Setup

### Prerequisites

- Python 3.9+
- PostgreSQL database access
- AWS credentials (for S3 upload)

### Installation

1. Clone the repository:
```bash
git clone https://github.com/yourusername/qc-report-generator.git
cd qc-report-generator
```

2. Install dependencies:
```bash
pip install -r requirements.txt
```

3. Create `.env` file with database credentials:
```bash
DB_HOST=your-db-host
DB_PORT=5432
DB_USER=your-username
DB_PASSWORD=your-password
DB_NAME=your-database
```

### Local Usage

```bash
# Generate report for all clients
python qc_report_generator.py

# Generate report for specific clients
python qc_report_generator.py --client-ids "1,2,3"

# Specify database and output
python qc_report_generator.py --db-name base_data_db --output-dir ./reports
```

## AWS Lambda Deployment

### 1. Create S3 Bucket

```bash
aws s3 mb s3://qsync-report-generator
```

### 2. Create Lambda Deployment Package

```bash
# Install dependencies in a package directory
pip install -r requirements.txt -t package/

# Copy source files
cp qc_report_generator.py lambda_handler.py db_utils.py package/

# Create deployment package
cd package
zip -r ../lambda_function.zip .
cd ..
```

### 3. Create Lambda Function

```bash
aws lambda create-function \
  --function-name qc-report-generator \
  --runtime python3.9 \
  --role arn:aws:iam::YOUR_ACCOUNT_ID:role/lambda-s3-execution-role \
  --handler lambda_handler.lambda_handler \
  --zip-file fileb://lambda_function.zip \
  --timeout 900 \
  --memory-size 1024 \
  --environment Variables="{DB_HOST=your-host,DB_PORT=5432,DB_USER=your-user,DB_PASSWORD=your-password,DB_NAME=your-db}"
```

### 4. Set Up IAM Role

The Lambda function needs permissions:
- S3: `s3:PutObject` on `qsync-report-generator` bucket
- VPC access (if database is in VPC)
- CloudWatch Logs: `logs:CreateLogGroup`, `logs:CreateLogStream`, `logs:PutLogEvents`

### 5. Invoke Lambda Function

```bash
aws lambda invoke \
  --function-name qc-report-generator \
  --payload '{"db_name":"base_data_db","client_ids":[1,2,3]}' \
  response.json
```

### Lambda Event Structure

```json
{
  "db_name": "base_data_db",
  "client_ids": [1, 2, 3],
  "customers_all": ["ZEPTO", "INSTAMART"],
  "customers_by_client": {
    "9": ["ZEPTO", "BLINKIT"],
    "14": ["INSTAMART"]
  }
}
```

## S3 Storage Structure

Reports are organized by date:

```
s3://qsync-report-generator/
├── 16-Feb-2026/
│   ├── QC_report_20260216_093000.xlsx
│   └── QC_report_20260216_153000.xlsx
├── 17-Feb-2026/
│   └── QC_report_20260217_093000.xlsx
└── ...
```

## Report Sheets

1. **Status Report**: Client-level summary with red/yellow flags
2. **Platform Report**: Metrics broken down by platform/customer
3. **Funnel Data**: Detailed payment funnel analysis
4. **E-invoice Reports**: GST sync status tracking
5. **RCA Wrong Matches**: Root cause analysis for mismatches

## Configuration

### Thresholds (in qc_report_generator.py)

```python
ORPHAN_YELLOW_MIN = 0.03  # 3%
ORPHAN_RED_MIN = 0.05     # 5%
OVERDUE_RED_MIN = 0.15    # 15%
NO_GRN_RED_MIN = 0.10     # 10%
SHORT_GRN_RED_MIN = 0.55  # 55%
PAID_RED_MAX = 0.50       # 50%
UPDATE_RED_MIN_DAYS = 14  # 14 days
```

### Client/Customer Filtering

Edit in `qc_report_generator.py`:

```python
RUN_CLIENT_IDS = [1, 2, 3]
RUN_CUSTOMERS = ["ZEPTO", "INSTAMART"]
RUN_CUSTOMERS_BY_CLIENT = {
    9: ["ZEPTO", "BLINKIT"],
    14: ["INSTAMART"]
}
```

## Scheduling

### EventBridge (CloudWatch Events)

Create a scheduled rule to run daily:

```bash
aws events put-rule \
  --name qc-report-daily \
  --schedule-expression "cron(0 9 * * ? *)"

aws events put-targets \
  --rule qc-report-daily \
  --targets "Id"="1","Arn"="arn:aws:lambda:region:account-id:function:qc-report-generator"
```

## Development

### Running Tests

```bash
python -m pytest tests/
```

### Code Style

```bash
black qc_report_generator.py lambda_handler.py db_utils.py
```

## Troubleshooting

### Common Issues

1. **ModuleNotFoundError: No module named 'db_utils'**
   - Ensure `db_utils.py` is in the same directory
   - For Lambda, include it in the deployment package

2. **Database Connection Failed**
   - Check `.env` file has correct credentials
   - For Lambda, verify environment variables
   - Ensure security groups allow database access

3. **S3 Upload Failed**
   - Verify IAM role has S3 permissions
   - Check bucket name and region

4. **Lambda Timeout**
   - Increase timeout (default 900s should be sufficient)
   - Optimize queries for large datasets

## Contributing

1. Fork the repository
2. Create a feature branch (`git checkout -b feature/amazing-feature`)
3. Commit your changes (`git commit -m 'Add amazing feature'`)
4. Push to the branch (`git push origin feature/amazing-feature`)
5. Open a Pull Request

## License

This project is licensed under the MIT License.

## Support

For issues or questions, please open an issue on GitHub.
