# IAM Identity Center Exporter

This Lambda function exports data from AWS IAM Identity Center to an Excel document in S3.

It fetches:
- Users
- Groups
- Group Memberships
- Permission Sets
- Account Assignments
- Managed Policies
- Inline Policies
- AWS Accounts

## Requirements

The lambda deployment package must include the `XlsxWriter` library since it is not built into the AWS Lambda Python runtime. `boto3` is included in the standard runtime, but you can package a newer version if needed.

## Environment Variables

- `S3_BUCKET_NAME` (required): The name of the S3 bucket to which the Excel file will be uploaded.

## IAM Permissions

The execution role for the Lambda function needs the following permissions:

```json
{
    "Version": "2012-10-17",
    "Statement": [
        {
            "Effect": "Allow",
            "Action": [
                "sso:ListInstances",
                "sso:ListPermissionSets",
                "sso:DescribePermissionSet",
                "sso:ListAccountsForProvisionedPermissionSet",
                "sso:ListAccountAssignments",
                "sso:ListManagedPoliciesInPermissionSet",
                "sso:GetInlinePolicyForPermissionSet",
                "identitystore:ListUsers",
                "identitystore:ListGroups",
                "identitystore:ListGroupMemberships",
                "organizations:ListAccounts"
            ],
            "Resource": "*"
        },
        {
            "Effect": "Allow",
            "Action": "s3:PutObject",
            "Resource": "arn:aws:s3:::YOUR_BUCKET_NAME/*"
        }
    ]
}
```

Replace `YOUR_BUCKET_NAME` with the name of your S3 bucket.

## Deployment Instructions

1.  **Install dependencies:**
    ```bash
    pip install XlsxWriter -t .
    ```
2.  **Package the function:**
    ```bash
    zip -r deployment_package.zip .
    ```
3.  **Deploy to AWS Lambda:**
    Create a Lambda function using the AWS Console or CLI.
    Set the runtime to Python 3.12.
    Upload the `deployment_package.zip`.
4.  **Configure Environment Variables:**
    Set the `S3_BUCKET_NAME` environment variable.
5.  **Assign IAM Role:**
    Attach an IAM role with the required permissions to the Lambda function.
    Ensure you adjust the Lambda timeout to an appropriate value (e.g., 1-5 minutes depending on the size of your organization).
