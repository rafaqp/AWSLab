import os
import io
import json
import boto3
import pytest
import openpyxl
from moto import mock_aws
from lambda_function import lambda_handler

@pytest.fixture
def aws_credentials():
    """Mocked AWS Credentials for moto."""
    os.environ['AWS_ACCESS_KEY_ID'] = 'testing'
    os.environ['AWS_SECRET_ACCESS_KEY'] = 'testing'
    os.environ['AWS_SECURITY_TOKEN'] = 'testing'
    os.environ['AWS_SESSION_TOKEN'] = 'testing'
    os.environ['AWS_DEFAULT_REGION'] = 'us-east-1'
    os.environ['S3_BUCKET_NAME'] = 'test-bucket'

@pytest.fixture
def mock_s3(aws_credentials):
    with mock_aws():
        s3 = boto3.client('s3', region_name='us-east-1')
        s3.create_bucket(Bucket='test-bucket')
        yield s3

@pytest.fixture
def mock_org(aws_credentials):
    with mock_aws():
        org = boto3.client('organizations', region_name='us-east-1')
        org.create_organization(FeatureSet='ALL')
        yield org

@pytest.fixture
def mock_identitystore(aws_credentials):
    with mock_aws():
        client = boto3.client('identitystore', region_name='us-east-1')
        yield client

@pytest.fixture
def mock_ssoadmin(aws_credentials):
    with mock_aws():
        client = boto3.client('sso-admin', region_name='us-east-1')
        yield client

from unittest.mock import patch, MagicMock

@patch('lambda_function.boto3.client')
def test_lambda_handler_fetching(mock_boto_client, mock_s3):
    # Moto does not fully support sso-admin actions like create_instance yet.
    # So we will mock boto3.client behavior for sso-admin, identitystore, and organizations.

    mock_sso_admin = MagicMock()
    mock_identitystore = MagicMock()
    mock_org = MagicMock()

    def side_effect(service_name, *args, **kwargs):
        if service_name == 'sso-admin':
            return mock_sso_admin
        elif service_name == 'identitystore':
            return mock_identitystore
        elif service_name == 'organizations':
            return mock_org
        elif service_name == 's3':
            return mock_s3
        return MagicMock()

    mock_boto_client.side_effect = side_effect

    # Mock responses
    # SSO Admin
    mock_sso_admin.get_paginator.return_value.paginate.side_effect = lambda **kwargs: [
        {'Instances': [{'InstanceArn': 'arn:aws:sso:::instance/ssoins-123', 'IdentityStoreId': 'd-123'}]},
        {'PermissionSets': ['arn:aws:sso:::permissionSet/ssoins-123/ps-456']},
        {'AccountIds': ['111111111111']},
        {'AccountAssignments': [{'AccountId': '111111111111', 'PermissionSetArn': 'arn:aws:sso:::permissionSet/ssoins-123/ps-456', 'PrincipalType': 'GROUP', 'PrincipalId': 'g-123'}]},
        {'AttachedManagedPolicies': [{'Name': 'AdministratorAccess', 'Arn': 'arn:aws:iam::aws:policy/AdministratorAccess'}]}
    ]

    mock_sso_admin.describe_permission_set.return_value = {
        'PermissionSet': {'PermissionSetArn': 'arn:aws:sso:::permissionSet/ssoins-123/ps-456', 'Name': 'Admin'}
    }
    mock_sso_admin.get_inline_policy_for_permission_set.return_value = {
        'InlinePolicy': '{"Statement": [{"Action": "*", "Resource": "*", "Effect": "Allow"}]}'
    }

    # Identity Store
    mock_identitystore.get_paginator.return_value.paginate.side_effect = lambda **kwargs: [
        {'Users': [{'UserId': 'u-123', 'UserName': 'testuser'}]},
        {'Groups': [{'GroupId': 'g-123', 'DisplayName': 'testgroup'}]},
        {'GroupMemberships': [{'MembershipId': 'm-123', 'GroupId': 'g-123', 'MemberId': {'UserId': 'u-123'}}]}
    ]

    # Organizations
    mock_org.get_paginator.return_value.paginate.side_effect = lambda **kwargs: [
        {'Accounts': [{'Id': '111111111111', 'Name': 'Test Account', 'Status': 'ACTIVE'}]}
    ]

    # Run lambda handler
    event = {}
    context = {}
    response = lambda_handler(event, context)

    assert response['statusCode'] == 200
    assert json.loads(response['body']) == 'Data fetching and upload successful'

    # Verify S3 upload
    objects = mock_s3.list_objects_v2(Bucket='test-bucket').get('Contents', [])
    assert len(objects) == 1
    file_key = objects[0]['Key']
    assert file_key.startswith('iam-identity-center-export-')
    assert file_key.endswith('.xlsx')

    # Download file and verify with openpyxl
    s3_object = mock_s3.get_object(Bucket='test-bucket', Key=file_key)
    file_content = s3_object['Body'].read()

    workbook = openpyxl.load_workbook(io.BytesIO(file_content))
    assert 'Users' in workbook.sheetnames
    assert 'Groups' in workbook.sheetnames
    assert 'AWS Accounts' in workbook.sheetnames

    # Check Users sheet
    users_sheet = workbook['Users']
    assert users_sheet['A1'].value == 'UserId'
    assert users_sheet['B1'].value == 'UserName'
    assert users_sheet['A2'].value == 'u-123'
    assert users_sheet['B2'].value == 'testuser'

    # Check AWS Accounts sheet
    accounts_sheet = workbook['AWS Accounts']
    assert accounts_sheet['A1'].value == 'Id'
    assert accounts_sheet['B1'].value == 'Name'
    assert accounts_sheet['A2'].value == '111111111111'
    assert accounts_sheet['B2'].value == 'Test Account'
