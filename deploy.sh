#!/bin/bash

# QC Report Generator - Lambda Deployment Script

set -e

echo "Starting Lambda deployment process..."

# Configuration
FUNCTION_NAME="qc-report-generator"
RUNTIME="python3.9"
HANDLER="lambda_handler.lambda_handler"
TIMEOUT=900
MEMORY_SIZE=1024
S3_BUCKET="qsync-report-generator"

# Colors for output
RED='\033[0;31m'
GREEN='\033[0;32m'
YELLOW='\033[1;33m'
NC='\033[0m' # No Color

# Check if AWS CLI is installed
if ! command -v aws &> /dev/null; then
    echo -e "${RED}Error: AWS CLI is not installed. Please install it first.${NC}"
    exit 1
fi

# Check if IAM role ARN is provided
if [ -z "$1" ]; then
    echo -e "${YELLOW}Usage: ./deploy.sh <IAM_ROLE_ARN>${NC}"
    echo "Example: ./deploy.sh arn:aws:iam::123456789012:role/lambda-s3-execution-role"
    exit 1
fi

IAM_ROLE_ARN=$1

echo -e "${GREEN}Creating S3 bucket: ${S3_BUCKET}${NC}"
aws s3 mb s3://${S3_BUCKET} 2>/dev/null || echo "Bucket already exists"

# Create package directory
echo -e "${GREEN}Creating deployment package...${NC}"
rm -rf package
mkdir -p package

# Install dependencies
echo "Installing Python dependencies..."
pip install -r requirements.txt -t package/

# Copy source files
echo "Copying source files..."
cp qc_report_generator.py package/
cp lambda_handler.py package/
cp db_utils.py package/

# Create zip file
echo "Creating zip file..."
cd package
zip -r ../lambda_function.zip . > /dev/null
cd ..

echo -e "${GREEN}Deployment package created: lambda_function.zip${NC}"

# Check if function exists
FUNCTION_EXISTS=$(aws lambda get-function --function-name ${FUNCTION_NAME} 2>&1 || true)

if echo "$FUNCTION_EXISTS" | grep -q "ResourceNotFoundException"; then
    echo -e "${YELLOW}Function does not exist. Creating new Lambda function...${NC}"
    
    # Prompt for database credentials
    read -p "Enter DB_HOST: " DB_HOST
    read -p "Enter DB_PORT (default 5432): " DB_PORT
    DB_PORT=${DB_PORT:-5432}
    read -p "Enter DB_USER: " DB_USER
    read -sp "Enter DB_PASSWORD: " DB_PASSWORD
    echo
    read -p "Enter DB_NAME: " DB_NAME
    
    aws lambda create-function \
        --function-name ${FUNCTION_NAME} \
        --runtime ${RUNTIME} \
        --role ${IAM_ROLE_ARN} \
        --handler ${HANDLER} \
        --zip-file fileb://lambda_function.zip \
        --timeout ${TIMEOUT} \
        --memory-size ${MEMORY_SIZE} \
        --environment Variables="{DB_HOST=${DB_HOST},DB_PORT=${DB_PORT},DB_USER=${DB_USER},DB_PASSWORD=${DB_PASSWORD},DB_NAME=${DB_NAME}}"
    
    echo -e "${GREEN}Lambda function created successfully!${NC}"
else
    echo -e "${YELLOW}Function exists. Updating Lambda function...${NC}"
    
    aws lambda update-function-code \
        --function-name ${FUNCTION_NAME} \
        --zip-file fileb://lambda_function.zip
    
    echo -e "${GREEN}Lambda function updated successfully!${NC}"
fi

# Clean up
echo "Cleaning up..."
rm -rf package
rm lambda_function.zip

echo -e "${GREEN}Deployment complete!${NC}"
echo ""
echo "To invoke the function, run:"
echo "aws lambda invoke --function-name ${FUNCTION_NAME} --payload '{\"db_name\":\"base_data_db\"}' response.json"
