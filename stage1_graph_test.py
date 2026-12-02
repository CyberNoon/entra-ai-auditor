import os
import requests
from dotenv import load_dotenv

load_dotenv()

TENANT_ID = os.getenv("PEARSON_TENANT_ID")
CLIENT_ID = os.getenv("PEARSON_CLIENT_ID")
CLIENT_SECRET = os.getenv("PEARSON_CLIENT_SECRET")

def get_graph_token():
    # OAuth 2.0 token endpoint specific to the Pearson tenant
    url = f"https://login.microsoftonline.com/{TENANT_ID}/oauth2/v2.0/token"
    # Payload requesting an app-only token with all consented Graph roles (.default)
    data = {
        "client_id": CLIENT_ID,
        "client_secret": CLIENT_SECRET,
        "scope": "https://graph.microsoft.com/.default",
        "grant_type": "client_credentials"
    }
    resp = requests.post(url, data=data)
    resp.raise_for_status()
    return resp.json()["access_token"]

# Obtain the JWT Bearer token and attach it to the Authorization header
token = get_graph_token()
headers = {"Authorization": f"Bearer {token}"}

# Query Microsoft Graph /users endpoint for basic profile attributes
users = requests.get(
    "https://graph.microsoft.com/v1.0/users?$select=displayName,userPrincipalName,userType,accountEnabled",
    headers=headers
).json()

print(f"Successfully retrieved {len(users.get('value', []))} users:")
for u in users.get("value", [])[:34]:
    print(f" - {u['displayName']} ({u['userPrincipalName']}) | Type: {u['userType']}")
