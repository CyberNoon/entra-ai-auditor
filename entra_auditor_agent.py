import os
import json
import requests
from dotenv import load_dotenv
from openai import AzureOpenAI

load_dotenv()

# Initialize "The Brain" (Cybersteps Azure OpenAI)
ai_client = AzureOpenAI(
    azure_endpoint=os.getenv("AZURE_OPENAI_ENDPOINT"),
    api_key=os.getenv("AZURE_OPENAI_API_KEY"),
    api_version="2024-08-01-preview"
)
DEPLOYMENT = os.getenv("AZURE_OPENAI_DEPLOYMENT")

# Load credentials for "The Target" (Pearson Lab Tenant)
TENANT_ID = os.getenv("PEARSON_TENANT_ID")
CLIENT_ID = os.getenv("PEARSON_CLIENT_ID")
CLIENT_SECRET = os.getenv("PEARSON_CLIENT_SECRET")

def get_graph_headers():
    """Authenticates to Pearson Entra ID via Client Credentials and returns Bearer headers."""
    url = f"https://login.microsoftonline.com/{TENANT_ID}/oauth2/v2.0/token"
    payload = {
        "client_id": CLIENT_ID,
        "client_secret": CLIENT_SECRET,
        "scope": "https://graph.microsoft.com/.default",
        "grant_type": "client_credentials"
    }
    res = requests.post(url, data=payload)
    res.raise_for_status()
    return {"Authorization": f"Bearer {res.json()['access_token']}"}

def graph_get(endpoint):
    """Performs a paginated GET request against Microsoft Graph v1.0, following @odata.nextLink."""
    headers = get_graph_headers()
    url = f"https://graph.microsoft.com/v1.0{endpoint}"
    results = []
    while url:
        res = requests.get(url, headers=headers)
        if res.status_code != 200:
            return {"error": res.status_code, "details": res.text}
        data = res.json()
        if "value" in data:
            results.extend(data["value"])
            url = data.get("@odata.nextLink")
        else:
            return data
    return results

def get_users_and_mfa_status():
    """Tool 1: Joins /users with /reports/authenticationMethods/userRegistrationDetails to spot MFA gaps."""
    users = graph_get("/users?$select=id,displayName,userPrincipalName,userType,accountEnabled,createdDateTime")
    mfa = graph_get("/reports/authenticationMethods/userRegistrationDetails")
    mfa_map = {}
    if isinstance(mfa, list):
        for entry in mfa:
            mfa_map[entry.get("id")] = {
                "isMfaRegistered": entry.get("isMfaRegistered"),
                "isMfaCapable": entry.get("isMfaCapable"),
                "methodsRegistered": entry.get("methodsRegistered", [])
            }
    enriched_users = []
    if isinstance(users, list):
        for u in users:
            u["mfaStatus"] = mfa_map.get(u["id"], "Unknown / No Data")
            enriched_users.append(u)
    return json.dumps(enriched_users, indent=2)

def get_directory_roles_and_members():
    """Tool 2: Lists active directory roles (e.g., Global Administrator) and expands their members."""
    roles = graph_get("/directoryRoles?$expand=members")
    summary = []
    if isinstance(roles, list):
        for r in roles:
            members = [
                {
                    "id": m.get("id"),
                    "displayName": m.get("displayName"),
                    "userPrincipalName": m.get("userPrincipalName"),
                    "odataType": m.get("@odata.type")
                }
                for m in r.get("members", [])
            ]
            if members:
                summary.append({
                    "roleName": r.get("displayName"),
                    "roleId": r.get("id"),
                    "members": members
                })
    return json.dumps(summary, indent=2)

def get_conditional_access_policies():
    """Tool 3: Fetches Conditional Access policies to detect disabled rules, missing MFA, or legacy auth."""
    policies = graph_get("/identity/conditionalAccess/policies")
    return json.dumps(policies, indent=2)

def get_service_principals_and_permissions():
    """Tool 4: Audits custom Service Principals, translates AppRole GUIDs to names, and fetches owners."""
    sps = graph_get("/servicePrincipals?$filter=servicePrincipalType eq 'Application'&$select=id,appId,displayName,appOwnerOrganizationId")
    # Build a lookup dictionary mapping Microsoft Graph AppRole GUIDs to readable permission names
    graph_sp = graph_get("/servicePrincipals?$filter=appId eq '00000003-0000-0000-c000-000000000000'")
    role_lookup = {}
    if isinstance(graph_sp, list) and graph_sp:
        for role in graph_sp[0].get("appRoles", []):
            role_lookup[role["id"]] = role["value"]

    audit_list = []
    if isinstance(sps, list):
        for sp in sps:
            # Skip built-in Microsoft first-party applications
            if sp.get("appOwnerOrganizationId") == "f8cdef31-a31e-4b4a-93e4-5f571e91255a":
                continue
            sp_id = sp["id"]
            assignments = graph_get(f"/servicePrincipals/{sp_id}/appRoleAssignments")
            owners = graph_get(f"/servicePrincipals/{sp_id}/owners?$select=id,displayName,userPrincipalName")
            perms = []
            if isinstance(assignments, list):
                for a in assignments:
                    role_id = a.get("appRoleId")
                    perms.append(role_lookup.get(role_id, role_id))
            audit_list.append({
                "displayName": sp.get("displayName"),
                "appId": sp.get("appId"),
                "objectId": sp_id,
                "assignedPermissions": perms,
                "owners": owners
            })
    return json.dumps(audit_list, indent=2)

def get_groups_and_memberships():
    """Tool 5: Inspects groups for role-assignable flags, dynamic membership rules, members, and owners."""
    groups = graph_get("/groups?$select=id,displayName,securityEnabled,isAssignableToRole,membershipRule,groupTypes")
    result = []
    if isinstance(groups, list):
        for g in groups:
            gid = g["id"]
            members = graph_get(f"/groups/{gid}/members?$select=id,displayName,userPrincipalName")
            owners = graph_get(f"/groups/{gid}/owners?$select=id,displayName,userPrincipalName")
            g["members"] = members
            g["owners"] = owners
            result.append(g)
    return json.dumps(result, indent=2)

def get_administrative_units():
    """Tool 6: Fetches Administrative Units, restriction flags, members, and scoped role assignments."""
    aus = graph_get("/directory/administrativeUnits?$expand=members")
    result = []
    if isinstance(aus, list):
        for au in aus:
            au_id = au.get("id")
            scoped_roles = graph_get(f"/directory/administrativeUnits/{au_id}/scopedRoleMembers")
            au["scopedRoleMembers"] = scoped_roles
            result.append(au)
    return json.dumps(result, indent=2)


# JSON schema menu exposed to gpt-4o so it knows which tools exist and when to call them
TOOLS = [
    {
        "type": "function",
        "function": {
            "name": "get_users_and_mfa_status",
            "description": "Retrieve all Entra ID users, guest accounts, account status, and MFA registration details."
        }
    },
    {
        "type": "function",
        "function": {
            "name": "get_directory_roles_and_members",
            "description": "Retrieve all active Entra ID directory roles (e.g., Global Administrator) and their assigned users or service principals."
        }
    },
    {
        "type": "function",
        "function": {
            "name": "get_conditional_access_policies",
            "description": "Retrieve all Conditional Access policies to inspect state (enabled/disabled), MFA requirements, and legacy authentication controls."
        }
    },
    {
        "type": "function",
        "function": {
            "name": "get_service_principals_and_permissions",
            "description": "Retrieve custom applications/service principals, their assigned Microsoft Graph API permissions, and their owners to spot privilege escalation paths."
        }
    },
    {
        "type": "function",
        "function": {
            "name": "get_groups_and_memberships",
            "description": "Retrieve Entra ID groups, role-assignable groups, dynamic membership rules, members, and owners."
        }
    },
    {
        "type": "function",
        "function": {
            "name": "get_administrative_units",
            "description": "Retrieve Entra ID Administrative Units, member management restriction flags, members, and scoped role assignments."
        }
    }
]



# Dispatcher dictionary mapping tool names to Python functions
AVAILABLE_FUNCTIONS = {
    "get_users_and_mfa_status": get_users_and_mfa_status,
    "get_directory_roles_and_members": get_directory_roles_and_members,
    "get_conditional_access_policies": get_conditional_access_policies,
    "get_service_principals_and_permissions": get_service_principals_and_permissions,
    "get_groups_and_memberships": get_groups_and_memberships,
    "get_administrative_units": get_administrative_units
}

# Auditor persona and structured reporting rules
SYSTEM_PROMPT = """
You are an elite Microsoft Entra ID Security Auditor and Red Team Analyst.
Your job is to inspect live tenant configuration data via your tools and identify security misconfigurations, identity risks, and privilege escalation paths.

Rules:
1. NEVER guess tenant data. Always call the appropriate tools first to gather evidence.
2. Cross-reference data across tools (e.g., match Global Administrators from `get_directory_roles_and_members` against `get_users_and_mfa_status` to check if admins lack MFA).
3. Inspect App Registrations / Service Principals for dangerous permissions (e.g., `RoleManagement.ReadWrite.Directory`, `AppRoleAssignment.ReadWrite.All`, `Application.ReadWrite.All`, `User.ReadWrite.All`) and check who owns them.
4. Inspect Groups for `isAssignableToRole: true` or insecure `membershipRule` expressions that could allow unauthorized privilege escalation.
5. Inspect Conditional Access policies to see if policies are disabled (`state: disabled` or `enabledForReportingButNotEnforced`) or fail to block legacy authentication.
6. For every finding, structure your output clearly:
   - **Finding Title & Severity** (Critical / High / Medium / Low)
   - **Affected Entities** (Exact UPNs, App IDs, Role names, or Policy names)
   - **Risk & Exploitation Path** (How an attacker can abuse this)
   - **Remediation** (Concrete steps to fix it)
"""

def run_agent():
    messages = [{"role": "system", "content": SYSTEM_PROMPT}]
    print("=== Entra ID AI Security Auditor Ready (type 'exit' to quit, or 'full audit' for a complete report) ===\n")

    while True:
        user_input = input("You > ").strip()
        if user_input.lower() in ("exit", "quit"):
            break
        if not user_input:
            continue

        # Expand the 'full audit' shortcut into a comprehensive audit prompt
        if user_input.lower() == "full audit":
            user_input = (
                "Perform a comprehensive security audit of the Entra ID tenant. "
                "Check all users and MFA coverage, privileged directory roles, Conditional Access policies, "
                "groups, and custom service principals/app permissions. Identify every vulnerability and privilege escalation path."
            )

        messages.append({"role": "user", "content": user_input})

        # Inner agentic loop: keeps running until gpt-4o stops requesting tools and outputs a final answer
        while True:
            response = ai_client.chat.completions.create(
                model=DEPLOYMENT,
                messages=messages,
                tools=TOOLS,
                tool_choice="auto"
            )
            msg = response.choices[0].message
            messages.append(msg)

            # If the model did not request any tool calls, print the final report
            if not msg.tool_calls:
                print(f"\nAuditor >\n{msg.content}\n")
                if "Finding" in msg.content or "Severity" in msg.content:
                    with open("entra_audit_report.md", "w", encoding="utf-8") as f:
                        f.write(msg.content)
                    print("[Saved latest report to entra_audit_report.md]\n")
                break

            # Execute each requested Graph API tool locally and feed the JSON result back to gpt-4o
            for tool_call in msg.tool_calls:
                fn_name = tool_call.function.name
                print(f"  [Tool Call] Querying Pearson Graph API -> {fn_name}()...")
                fn_result = AVAILABLE_FUNCTIONS[fn_name]()
                messages.append({
                    "role": "tool",
                    "tool_call_id": tool_call.id,
                    "content": fn_result
                })

if __name__ == "__main__":
    run_agent()
