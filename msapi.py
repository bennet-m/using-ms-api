from msal import PublicClientApplication
import requests

client_id = "fe119c03-4164-4e3a-a4b6-ccb36629a035"
authority = "https://login.microsoftonline.com/organizations"
redirect_uri = "http://localhost"
scopes = [
    "https://api.fabric.microsoft.com/Workspace.ReadWrite.All",
    "https://api.fabric.microsoft.com/Item.ReadWrite.All",
    "https://api.fabric.microsoft.com/SqlEndpoint.ReadWrite.All"
]
workspace_id = "0d7acb4f-315d-4df4-8633-6392df5f7063"

# get access token
app = PublicClientApplication(client_id=client_id, authority=authority)
result = app.acquire_token_interactive(scopes=scopes)
if "access_token" not in result:
    raise Exception("Token acquisition failed: " + str(result))
token = result["access_token"]
print("Got access token")

# get SQL eqndpoints
headers = {"Authorization": f"Bearer {token}"}
base_url = f"https://api.fabric.microsoft.com/v1/workspaces/{workspace_id}/"

resp = requests.get(base_url + "sqlEndpoints", headers=headers)
if resp.status_code != 200:
    raise Exception(f"Failed to list SQL endpoints: {resp.status_code} {resp.text}")

sql_endpoints = resp.json()["value"]
print("Found SQL Endpoints:")
for e in sql_endpoints:
    print(f" - {e['displayName']} ({e['id']})")

# Get connection string for arbitrary endpoint (0 wasn't working)
sql_endpoint_id = sql_endpoints[1]["id"]
resp = requests.get(
    f"{base_url}sqlEndpoints/{sql_endpoint_id}/connectionString",
    headers=headers
)
if resp.status_code != 200:
    raise Exception(f"Failed to get connection string: {resp.status_code} {resp.text}")

conn_str = resp.json()["connectionString"]
print("SQL connection string:")
print(conn_str)

# Get all items (datasets, lakehouses, reports, etc.)
resp = requests.get(base_url + "items", headers=headers)
if resp.status_code != 200:
    raise Exception(f"Failed to list items: {resp.status_code} {resp.text}")

items = resp.json()["value"]
print("\nWorkspace Items:")
for item in items:
    print(f" - {item['displayName']} ({item['type']})")

# Explore lakehouses
lakehouses = [i for i in items if i["type"].lower() == "lakehouse"]
if lakehouses:
    lakehouse_id = lakehouses[0]["id"]
    print(f"\nExploring Lakehouse: {lakehouses[0]['displayName']} ({lakehouse_id})")

    # List tables in the lakehouse
    lake_url = f"{base_url}lakehouses/{lakehouse_id}/tables"
    resp = requests.get(lake_url, headers=headers)
    if resp.status_code == 200:
        data = resp.json()
        tables = data.get("data", [])
        print("\nTables in Lakehouse:")
        if not tables:
            print("   (No tables found)")
        for i, t in enumerate(tables, start=1):
            name = t.get("name", "<unknown>")
            fmt = t.get("format", "<unknown>")
            typ = t.get("type", "<unknown>")
            loc = t.get("location", "")
            short_loc = loc.split("@")[0].replace("abfss://", "")  # shorten URI for readability
            print(f" {i:2d}. {name}")
            print(f"     Type:   {typ}")
            print(f"     Format: {fmt}")
            print(f"     Path:   {short_loc}...")
    else:
        print("Could not fetch tables:")
        print(resp.status_code, resp.text)
