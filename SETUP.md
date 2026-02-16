# GitHub Repository Setup Guide

## Step 1: Initialize Git Repository

```bash
cd /Users/dhruvasthana/Desktop/qc-report-generator
git init
git add .
git commit -m "Initial commit: QC Report Generator with Lambda support"
```

## Step 2: Create GitHub Repository

1. Go to [GitHub](https://github.com/new)
2. Repository name: `qc-report-generator`
3. Description: `Automated QC Report Generator for invoice and GRN analysis with AWS Lambda and S3 integration`
4. Choose **Private** or **Public**
5. **Do NOT** initialize with README (we already have one)
6. Click "Create repository"

## Step 3: Link and Push to GitHub

Replace `YOUR_USERNAME` with your GitHub username:

```bash
git remote add origin https://github.com/YOUR_USERNAME/qc-report-generator.git
git branch -M main
git push -u origin main
```

Or if using SSH:

```bash
git remote add origin git@github.com:YOUR_USERNAME/qc-report-generator.git
git branch -M main
git push -u origin main
```

## Step 4: Set Up AWS Lambda

### Prerequisites

1. **Create IAM Role** for Lambda:

```bash
# Create trust policy
cat > trust-policy.json << EOF
{
  "Version": "2012-10-17",
  "Statement": [
    {
      "Effect": "Allow",
      "Principal": {
        "Service": "lambda.amazonaws.com"
      },
      "Action": "sts:AssumeRole"
    }
  ]
}
EOF

# Create IAM role
aws iam create-role \
  --role-name lambda-qc-report-role \
  --assume-role-policy-document file://trust-policy.json

# Attach policies
aws iam attach-role-policy \
  --role-name lambda-qc-report-role \
  --policy-arn arn:aws:iam::aws:policy/service-role/AWSLambdaBasicExecutionRole

# Create and attach custom policy for S3
aws iam put-role-policy \
  --role-name lambda-qc-report-role \
  --policy-name S3AccessPolicy \
  --policy-document file://lambda-iam-policy.json
```

2. **Get the Role ARN**:

```bash
aws iam get-role --role-name lambda-qc-report-role --query 'Role.Arn' --output text
```

### Deploy to Lambda

```bash
./deploy.sh arn:aws:iam::YOUR_ACCOUNT_ID:role/lambda-qc-report-role
```

The script will prompt you for database credentials:
- DB_HOST
- DB_PORT (default: 5432)
- DB_USER
- DB_PASSWORD
- DB_NAME

### Test the Lambda Function

```bash
./test_lambda.sh
```

## Step 5: Schedule with EventBridge

Create a daily schedule (9 AM UTC):

```bash
# Create EventBridge rule
aws events put-rule \
  --name qc-report-daily-schedule \
  --schedule-expression "cron(0 9 * * ? *)" \
  --description "Daily QC Report Generation"

# Add Lambda as target
aws events put-targets \
  --rule qc-report-daily-schedule \
  --targets "Id"="1","Arn"="arn:aws:lambda:REGION:ACCOUNT_ID:function:qc-report-generator"

# Grant EventBridge permission to invoke Lambda
aws lambda add-permission \
  --function-name qc-report-generator \
  --statement-id EventBridgeInvoke \
  --action lambda:InvokeFunction \
  --principal events.amazonaws.com \
  --source-arn arn:aws:events:REGION:ACCOUNT_ID:rule/qc-report-daily-schedule
```

## Step 6: Verify S3 Bucket

```bash
# Check if bucket exists
aws s3 ls s3://qsync-report-generator/

# After running the function, check the reports
aws s3 ls s3://qsync-report-generator/ --recursive
```

## Step 7: Monitor and Logs

View Lambda logs:

```bash
aws logs tail /aws/lambda/qc-report-generator --follow
```

## Environment Variables

The Lambda function uses these environment variables:

- `DB_HOST`: PostgreSQL host
- `DB_PORT`: PostgreSQL port (default: 5432)
- `DB_USER`: Database username
- `DB_PASSWORD`: Database password
- `DB_NAME`: Database name

To update environment variables:

```bash
aws lambda update-function-configuration \
  --function-name qc-report-generator \
  --environment Variables="{DB_HOST=new-host,DB_PORT=5432,DB_USER=new-user,DB_PASSWORD=new-password,DB_NAME=new-db}"
```

## Updating the Function

After making code changes:

```bash
# Commit changes
git add .
git commit -m "Your commit message"
git push

# Redeploy to Lambda
./deploy.sh arn:aws:iam::YOUR_ACCOUNT_ID:role/lambda-qc-report-role
```

## Manual Invocation

Invoke with custom parameters:

```bash
aws lambda invoke \
  --function-name qc-report-generator \
  --payload '{
    "db_name": "base_data_db",
    "client_ids": [1, 2, 3],
    "customers_all": ["ZEPTO", "INSTAMART"]
  }' \
  --cli-binary-format raw-in-base64-out \
  response.json
```

## Troubleshooting

### Issue: Lambda timeout
**Solution**: Increase timeout
```bash
aws lambda update-function-configuration \
  --function-name qc-report-generator \
  --timeout 900
```

### Issue: Out of memory
**Solution**: Increase memory
```bash
aws lambda update-function-configuration \
  --function-name qc-report-generator \
  --memory-size 2048
```

### Issue: Can't connect to database
**Solution**: If database is in VPC, configure Lambda VPC settings
```bash
aws lambda update-function-configuration \
  --function-name qc-report-generator \
  --vpc-config SubnetIds=subnet-xxx,subnet-yyy,SecurityGroupIds=sg-xxx
```

## Cost Estimation

Approximate AWS costs (monthly):

- **S3 Storage**: $0.023/GB for first 50TB (minimal for Excel files)
- **Lambda**: 
  - First 1M requests free, then $0.20 per 1M requests
  - First 400,000 GB-seconds free, then $0.0000166667 per GB-second
- **Data Transfer**: First 100GB free per month

**Estimated monthly cost for daily reports**: < $1

## Support

For issues:
1. Check CloudWatch Logs
2. Review IAM permissions
3. Verify database connectivity
4. Open GitHub issue

## Security Best Practices

1. ✅ Use AWS Secrets Manager for database credentials (instead of environment variables)
2. ✅ Enable S3 bucket encryption
3. ✅ Use VPC for database access
4. ✅ Implement least-privilege IAM policies
5. ✅ Enable CloudTrail for audit logging
