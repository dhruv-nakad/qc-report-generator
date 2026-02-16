# Quick Start Guide

## 🚀 Deploy to AWS in 5 Minutes

### 1. Create GitHub Repository

```bash
# Go to: https://github.com/new
# Repository name: qc-report-generator
# Click "Create repository"

# Then run:
git remote add origin https://github.com/YOUR_USERNAME/qc-report-generator.git
git push -u origin main
```

### 2. Set Up AWS IAM Role

```bash
# Create trust policy
cat > trust-policy.json << 'EOF'
{
  "Version": "2012-10-17",
  "Statement": [{
    "Effect": "Allow",
    "Principal": {"Service": "lambda.amazonaws.com"},
    "Action": "sts:AssumeRole"
  }]
}
EOF

# Create role
aws iam create-role \
  --role-name lambda-qc-report-role \
  --assume-role-policy-document file://trust-policy.json

# Attach policies
aws iam attach-role-policy \
  --role-name lambda-qc-report-role \
  --policy-arn arn:aws:iam::aws:policy/service-role/AWSLambdaBasicExecutionRole

aws iam put-role-policy \
  --role-name lambda-qc-report-role \
  --policy-name S3AccessPolicy \
  --policy-document file://lambda-iam-policy.json

# Get role ARN (save this!)
aws iam get-role --role-name lambda-qc-report-role --query 'Role.Arn' --output text
```

### 3. Deploy to Lambda

```bash
./deploy.sh arn:aws:iam::YOUR_ACCOUNT_ID:role/lambda-qc-report-role
```

When prompted, enter your database credentials:
- DB_HOST: `your-database-host.amazonaws.com`
- DB_PORT: `5432`
- DB_USER: `your_username`
- DB_PASSWORD: `your_password`
- DB_NAME: `your_database`

### 4. Test It

```bash
./test_lambda.sh
```

### 5. View Reports in S3

```bash
aws s3 ls s3://qsync-report-generator/ --recursive
```

Reports will be organized by date:
```
s3://qsync-report-generator/16-Feb-2026/QC_report_20260216_093000.xlsx
```

## 📅 Schedule Daily Reports

```bash
# Run daily at 9 AM UTC
aws events put-rule \
  --name qc-report-daily \
  --schedule-expression "cron(0 9 * * ? *)"

# Get your Lambda ARN
LAMBDA_ARN=$(aws lambda get-function --function-name qc-report-generator --query 'Configuration.FunctionArn' --output text)

# Add Lambda as target
aws events put-targets \
  --rule qc-report-daily \
  --targets "Id"="1","Arn"="$LAMBDA_ARN"

# Grant permission
aws lambda add-permission \
  --function-name qc-report-generator \
  --statement-id EventBridgeInvoke \
  --action lambda:InvokeFunction \
  --principal events.amazonaws.com
```

## 🔧 Common Commands

### Update Lambda Code
```bash
./deploy.sh arn:aws:iam::YOUR_ACCOUNT_ID:role/lambda-qc-report-role
```

### Invoke Manually
```bash
aws lambda invoke \
  --function-name qc-report-generator \
  --payload '{"db_name":"base_data_db"}' \
  response.json && cat response.json
```

### Check Logs
```bash
aws logs tail /aws/lambda/qc-report-generator --follow
```

### Download Latest Report
```bash
# List all reports
aws s3 ls s3://qsync-report-generator/ --recursive

# Download specific report
aws s3 cp s3://qsync-report-generator/16-Feb-2026/QC_report_20260216_093000.xlsx ./
```

### Update Environment Variables
```bash
aws lambda update-function-configuration \
  --function-name qc-report-generator \
  --environment Variables="{DB_HOST=new-host,DB_PORT=5432,DB_USER=user,DB_PASSWORD=pass,DB_NAME=db}"
```

## 🛠️ Troubleshooting

### Lambda Timeout
```bash
aws lambda update-function-configuration \
  --function-name qc-report-generator \
  --timeout 900 \
  --memory-size 2048
```

### Can't Connect to Database
If your database is in a VPC:
```bash
aws lambda update-function-configuration \
  --function-name qc-report-generator \
  --vpc-config SubnetIds=subnet-xxx,subnet-yyy,SecurityGroupIds=sg-xxx
```

### Check S3 Permissions
```bash
aws s3api get-bucket-policy --bucket qsync-report-generator
```

## 📊 S3 Folder Structure

```
qsync-report-generator/
├── 16-Feb-2026/
│   ├── QC_report_20260216_093000.xlsx
│   └── QC_report_20260216_153000.xlsx
├── 17-Feb-2026/
│   └── QC_report_20260217_093000.xlsx
└── 18-Feb-2026/
    └── QC_report_20260218_093000.xlsx
```

## 💡 Tips

1. **First deployment**: Use the deploy script, it handles everything
2. **Regular updates**: Just run deploy script again after code changes
3. **Testing**: Use test_lambda.sh for quick testing
4. **Monitoring**: Enable CloudWatch alarms for failures
5. **Costs**: Should be <$1/month for daily reports

## 📞 Need Help?

Check detailed documentation in `SETUP.md` or open an issue on GitHub.
