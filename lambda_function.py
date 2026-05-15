import os
import io
import json
import boto3
from datetime import datetime

def get_sso_instances(sso_admin_client):
    instances = []
    paginator = sso_admin_client.get_paginator('list_instances')
    for page in paginator.paginate():
        instances.extend(page.get('Instances', []))
    return instances

def get_users(identitystore_client, identity_store_id):
    users = []
    paginator = identitystore_client.get_paginator('list_users')
    for page in paginator.paginate(IdentityStoreId=identity_store_id):
        users.extend(page.get('Users', []))
    return users

def get_groups(identitystore_client, identity_store_id):
    groups = []
    paginator = identitystore_client.get_paginator('list_groups')
    for page in paginator.paginate(IdentityStoreId=identity_store_id):
        groups.extend(page.get('Groups', []))
    return groups

def get_group_memberships(identitystore_client, identity_store_id, groups):
    memberships = []
    for group in groups:
        group_id = group['GroupId']
        paginator = identitystore_client.get_paginator('list_group_memberships')
        for page in paginator.paginate(IdentityStoreId=identity_store_id, GroupId=group_id):
            memberships.extend(page.get('GroupMemberships', []))
    return memberships

def get_permission_sets(sso_admin_client, instance_arn):
    permission_sets = []
    paginator = sso_admin_client.get_paginator('list_permission_sets')
    for page in paginator.paginate(InstanceArn=instance_arn):
        for ps_arn in page.get('PermissionSets', []):
            ps_desc = sso_admin_client.describe_permission_set(
                InstanceArn=instance_arn,
                PermissionSetArn=ps_arn
            )['PermissionSet']
            permission_sets.append(ps_desc)
    return permission_sets

def get_aws_accounts(org_client):
    accounts = []
    paginator = org_client.get_paginator('list_accounts')
    for page in paginator.paginate():
        accounts.extend(page.get('Accounts', []))
    return accounts

def get_account_assignments(sso_admin_client, instance_arn, permission_set_arns):
    assignments = []
    for ps_arn in permission_set_arns:
        paginator = sso_admin_client.get_paginator('list_accounts_for_provisioned_permission_set')
        try:
            for page in paginator.paginate(InstanceArn=instance_arn, PermissionSetArn=ps_arn):
                for account_id in page.get('AccountIds', []):
                    assignment_paginator = sso_admin_client.get_paginator('list_account_assignments')
                    for assignment_page in assignment_paginator.paginate(
                        InstanceArn=instance_arn,
                        AccountId=account_id,
                        PermissionSetArn=ps_arn
                    ):
                        assignments.extend(assignment_page.get('AccountAssignments', []))
        except Exception as e:
            print(f"Error fetching assignments for Permission Set {ps_arn}: {e}")
    return assignments

def get_managed_policies(sso_admin_client, instance_arn, permission_set_arns):
    policies = []
    for ps_arn in permission_set_arns:
        try:
            paginator = sso_admin_client.get_paginator('list_managed_policies_in_permission_set')
            for page in paginator.paginate(InstanceArn=instance_arn, PermissionSetArn=ps_arn):
                for policy in page.get('AttachedManagedPolicies', []):
                    policies.append({
                        'PermissionSetArn': ps_arn,
                        'Name': policy.get('Name'),
                        'Arn': policy.get('Arn')
                    })
        except Exception as e:
            print(f"Error fetching managed policies for Permission Set {ps_arn}: {e}")
    return policies

def get_inline_policies(sso_admin_client, instance_arn, permission_set_arns):
    policies = []
    for ps_arn in permission_set_arns:
        try:
            response = sso_admin_client.get_inline_policy_for_permission_set(
                InstanceArn=instance_arn,
                PermissionSetArn=ps_arn
            )
            if 'InlinePolicy' in response and response['InlinePolicy']:
                policies.append({
                    'PermissionSetArn': ps_arn,
                    'InlinePolicy': response['InlinePolicy']
                })
        except Exception as e:
            pass
    return policies

def fetch_iam_identity_center_data():
    sso_admin_client = boto3.client('sso-admin')
    identitystore_client = boto3.client('identitystore')
    org_client = boto3.client('organizations')

    data = {}

    instances = get_sso_instances(sso_admin_client)
    if not instances:
        return data

    instance = instances[0]
    instance_arn = instance['InstanceArn']
    identity_store_id = instance['IdentityStoreId']

    data['Users'] = get_users(identitystore_client, identity_store_id)
    data['Groups'] = get_groups(identitystore_client, identity_store_id)
    data['GroupMemberships'] = get_group_memberships(identitystore_client, identity_store_id, data['Groups'])
    data['PermissionSets'] = get_permission_sets(sso_admin_client, instance_arn)

    ps_arns = [ps['PermissionSetArn'] for ps in data['PermissionSets']]

    data['AWSAccounts'] = get_aws_accounts(org_client)
    data['AccountAssignments'] = get_account_assignments(sso_admin_client, instance_arn, ps_arns)
    data['ManagedPolicies'] = get_managed_policies(sso_admin_client, instance_arn, ps_arns)
    data['InlinePolicies'] = get_inline_policies(sso_admin_client, instance_arn, ps_arns)

    return data

import xlsxwriter

def write_data_to_worksheet(workbook, sheet_name, data, columns):
    worksheet = workbook.add_worksheet(sheet_name)
    bold = workbook.add_format({'bold': True})

    # Write headers
    for col_num, col_name in enumerate(columns):
        worksheet.write(0, col_num, col_name, bold)

    # Write data
    for row_num, row_data in enumerate(data, start=1):
        for col_num, col_name in enumerate(columns):
            worksheet.write(row_num, col_num, str(row_data.get(col_name, '')))

def generate_excel_and_upload(data):
    s3_bucket = os.environ.get('S3_BUCKET_NAME')
    if not s3_bucket:
        print("S3_BUCKET_NAME environment variable not set.")
        return

    output = io.BytesIO()
    workbook = xlsxwriter.Workbook(output, {'in_memory': True})

    # Users
    users_data = [{'UserId': u.get('UserId'), 'UserName': u.get('UserName')} for u in data.get('Users', [])]
    write_data_to_worksheet(workbook, 'Users', users_data, ['UserId', 'UserName'])

    # Groups
    groups_data = [{'GroupId': g.get('GroupId'), 'DisplayName': g.get('DisplayName')} for g in data.get('Groups', [])]
    write_data_to_worksheet(workbook, 'Groups', groups_data, ['GroupId', 'DisplayName'])

    # Group Memberships
    memberships_data = [{'MembershipId': m.get('MembershipId'), 'GroupId': m.get('GroupId'), 'MemberId': m.get('MemberId', {}).get('UserId')} for m in data.get('GroupMemberships', [])]
    write_data_to_worksheet(workbook, 'Group Memberships', memberships_data, ['MembershipId', 'GroupId', 'MemberId'])

    # Permission Sets
    ps_data = [{'PermissionSetArn': p.get('PermissionSetArn'), 'Name': p.get('Name'), 'Description': p.get('Description', '')} for p in data.get('PermissionSets', [])]
    write_data_to_worksheet(workbook, 'Permission Sets', ps_data, ['PermissionSetArn', 'Name', 'Description'])

    # Account Assignments
    assignments_data = [{'AccountId': a.get('AccountId'), 'PermissionSetArn': a.get('PermissionSetArn'), 'PrincipalType': a.get('PrincipalType'), 'PrincipalId': a.get('PrincipalId')} for a in data.get('AccountAssignments', [])]
    write_data_to_worksheet(workbook, 'Account Assignments', assignments_data, ['AccountId', 'PermissionSetArn', 'PrincipalType', 'PrincipalId'])

    # Managed Policies
    managed_policies_data = data.get('ManagedPolicies', [])
    write_data_to_worksheet(workbook, 'Managed Policies', managed_policies_data, ['PermissionSetArn', 'Name', 'Arn'])

    # Inline Policies
    inline_policies_data = data.get('InlinePolicies', [])
    write_data_to_worksheet(workbook, 'Inline Policies', inline_policies_data, ['PermissionSetArn', 'InlinePolicy'])

    # AWS Accounts
    accounts_data = [{'Id': a.get('Id'), 'Name': a.get('Name'), 'Status': a.get('Status')} for a in data.get('AWSAccounts', [])]
    write_data_to_worksheet(workbook, 'AWS Accounts', accounts_data, ['Id', 'Name', 'Status'])

    workbook.close()
    output.seek(0)

    s3_client = boto3.client('s3')
    timestamp = datetime.now().strftime("%Y-%m-%d-%H-%M-%S")
    file_key = f"iam-identity-center-export-{timestamp}.xlsx"

    s3_client.put_object(
        Bucket=s3_bucket,
        Key=file_key,
        Body=output.getvalue()
    )
    print(f"Successfully uploaded {file_key} to s3://{s3_bucket}")


def lambda_handler(event, context):
    # Fetch data
    data = fetch_iam_identity_center_data()

    generate_excel_and_upload(data)

    return {
        'statusCode': 200,
        'body': json.dumps('Data fetching and upload successful')
    }
