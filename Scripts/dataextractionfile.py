import msal
import os
from dotenv import load_dotenv
from pathlib import Path
import requests
import pandas as pd
import os

# -----------------Load the .env file from the script directory----------
env_path = Path(__file__).resolve().parent / ".env"
load_dotenv(dotenv_path=env_path, override=True)

# ---------------- Configuration ----------------
clientid = os.getenv("CLIENT_ID")
tenantid = os.getenv("TENANT_ID")
authority = os.getenv("AUTHORITY")
scopes = os.getenv("SCOPES").split(",")
#redirect_uri = os.getenv("REDIRECT_URI")

bc_environment = os.getenv("BC_ENVIRONMENT")
companyid = os.getenv("BC_COMPANY_ID")
table = os.getenv("TABLE", "customers")  # Default to 'customers' table

# ---------------- Step 1: Interactive Login ----------------
#app = PublicClientApplication(client_id=clientid, authority=authority)
app = msal.PublicClientApplication(client_id=clientid, authority=authority)

# Try silent login first (from cache)
"""accounts = app.get_accounts()
if accounts:
    token_response = app.acquire_token_silent(scopes, account=accounts[0])
else:
    token_response = app.acquire_token_interactive(scopes=scopes)"""
token_response = app.acquire_token_interactive(scopes=scopes)
print("Token response:", token_response)  # 👈 Debug

if "access_token" not in token_response:
    raise Exception(f"❌ Failed to acquire token: {token_response}")

access_token = token_response["access_token"]

# ---------------- Step 2: Call Business Central API ----------------
headers = {"Authorization": f"Bearer {access_token}"}

# Example: Get companies
url = f"https://api.businesscentral.dynamics.com/v2.0/{tenantid}/{bc_environment}/api/v2.0/companies"
resp = requests.get(url, headers=headers)
resp.raise_for_status()
companies = resp.json()["value"]
companyid = companies[0]["id"]
print(f"Company ID: {companyid}")

# Example: Get customers
endpoint = f"https://api.businesscentral.dynamics.com/v2.0/{tenantid}/{bc_environment}/api/v2.0/companies({companyid})/{table}"
data = requests.get(endpoint, headers=headers).json()["value"]

# Convert to DataFrame and save
df = pd.DataFrame(data)
df.to_csv("bc_customers.csv", index=False)
print("✅ Customers exported to bc_customers.csv")
