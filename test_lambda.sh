#!/bin/bash

# Script to test Lambda function locally or remotely

set -e

GREEN='\033[0;32m'
YELLOW='\033[1;33m'
NC='\033[0m'

FUNCTION_NAME="qc-report-generator"

echo -e "${GREEN}Testing QC Report Generator Lambda Function${NC}"
echo ""

# Create test payload
cat > test_payload.json << EOF
{
  "db_name": "base_data_db",
  "client_ids": [1, 2, 3],
  "customers_all": [],
  "customers_by_client": {}
}
EOF

echo -e "${YELLOW}Test payload:${NC}"
cat test_payload.json
echo ""

# Invoke Lambda function
echo -e "${GREEN}Invoking Lambda function...${NC}"
aws lambda invoke \
    --function-name ${FUNCTION_NAME} \
    --payload file://test_payload.json \
    --cli-binary-format raw-in-base64-out \
    response.json

echo ""
echo -e "${GREEN}Response:${NC}"
cat response.json | python3 -m json.tool

# Check if successful
if grep -q '"statusCode": 200' response.json; then
    echo ""
    echo -e "${GREEN}✓ Test passed! Report generated successfully.${NC}"
    
    # Extract S3 path
    S3_KEY=$(cat response.json | python3 -c "import sys, json; print(json.load(sys.stdin)['body'])" | python3 -c "import sys, json; print(json.load(sys.stdin).get('s3_key', 'N/A'))")
    echo -e "${YELLOW}S3 Location: s3://qsync-report-generator/${S3_KEY}${NC}"
else
    echo ""
    echo -e "${RED}✗ Test failed. Check response above for errors.${NC}"
fi

# Clean up
rm test_payload.json
