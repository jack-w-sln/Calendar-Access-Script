import requests
import msal
# =========================
# CONFIG - FILL THESE IN
# =========================
TENANT_ID = "YOUR TENANT ID HERE"
CLIENT_ID = "YOUR CLIENT ID HERE"
CLIENT_SECRET = "YOUR CLIENT SECRET HERE"


AUTHORITY = f"https://login.microsoftonline.com/{TENANT_ID}"

SCOPES = [
    "Group.Read.All",
    "User.Read",
    "Calendars.Read"
]
# check documentation

# =========================
# AUTH (Device Code Flow)
# =========================
def get_token():
    app = msal.PublicClientApplication(CLIENT_ID, authority=AUTHORITY)

    flow = app.initiate_device_flow(scopes=SCOPES)

    if "user_code" not in flow:
        raise Exception("Failed to create device flow")

    print("\n🔐 Authenticate here:")
    print(flow["verification_uri"])
    print("Enter code:", flow["user_code"])

    result = app.acquire_token_by_device_flow(flow)

    if "access_token" in result:
        return result["access_token"]
    else:
        raise Exception(result.get("error_description"))

# =========================
# GRAPH CALLS
# =========================

def get_groups(token):
    url = "https://graph.microsoft.com/v1.0/groups"
    headers = {"Authorization": f"Bearer {token}"}

    r = requests.get(url, headers=headers)

    if r.status_code != 200:
        print("ERROR:", r.text)
        raise Exception("Failed to get groups")

    return r.json()["value"]


def get_events(token, group_id, start_date, end_date):
    url = f"https://graph.microsoft.com/v1.0/groups/{group_id}/calendarView"

    params = {
        "startDateTime": f"{start_date}T00:00:00",
        "endDateTime": f"{end_date}T23:59:59"
    }

    headers = {"Authorization": f"Bearer {token}"}

    r = requests.get(url, headers=headers, params=params)

    if r.status_code != 200:
        print("ERROR:", r.text)
        raise Exception("Failed to get events")

    return r.json()["value"]

# =========================
# MAIN
# =========================

def main():
    print("Authenticating with device login...")
    token = get_token()
    print("✅ Logged in\n")

    groups = get_groups(token)

    print("📋 Groups:\n")
    for g in groups:
        print(f"{g['displayName']} | ID: {g['id']}")

    group_id = input("\n👉 Enter Group ID: ").strip()

    print("\nEnter date range (YYYY-MM-DD)")
    start_date = input("Start date: ").strip()
    end_date = input("End date: ").strip()

    print("\n📅 Events:\n")

    events = get_events(token, group_id, start_date, end_date)

    if not events:
        print("No events found")
        return

    for e in events:
        print(f"""
Subject: {e['subject']}
Start: {e['start']['dateTime']}
End: {e['end']['dateTime']}
All Day: {e.get('isAllDay')}
""")

# =========================

if __name__ == "__main__":
    main()