import requests
import json
from pathlib import Path
from msal import ConfidentialClientApplication

# ─── Config (แก้แค่นี้) ───────────────────────────────────
TENANT_ID     = "XXXX"
CLIENT_ID     = "XXXX"
CLIENT_SECRET = "XXXX"
SITE_PATH     = "https://XXX365.sharepoint.com/sites/XXX/Shared%20Documents/Image"
WEBHOOK_URL   = "XXX"  # URL ใหม่
# ──────────────────────────────────────────────────────────


def get_access_token() -> str:
    app = ConfidentialClientApplication(
        CLIENT_ID,
        authority=f"https://login.microsoftonline.com/{TENANT_ID}",
        client_credential=CLIENT_SECRET,
    )
    result = app.acquire_token_for_client(
        scopes=["https://graph.microsoft.com/.default"]
    )
    if "access_token" not in result:
        raise RuntimeError(f"Token error: {result.get('error_description')}")
    return result["access_token"]


def parse_site_path(site_path: str) -> tuple[str, str, str]:
    """
    แยก URL เป็น hostname, site_relative, folder_path
    "https://scgo365.sharepoint.com/sites/SMLTeam/Shared%20Documents/Image"
        → ("scgo365.sharepoint.com", "sites/SMLTeam", "Shared Documents/Image")
    """
    from urllib.parse import urlparse, unquote

    parsed = urlparse(site_path)
    hostname = parsed.netloc                          # scgo365.sharepoint.com
    parts = unquote(parsed.path).strip("/").split("/")

    # /sites/SMLTeam  → index 0,1
    # ส่วนที่เหลือคือ folder path ใน drive
    site_relative = "/".join(parts[:2])               # sites/SMLTeam
    folder_path   = "/".join(parts[2:])               # Shared Documents/Image

    return hostname, site_relative, folder_path


def get_site_id(token: str, hostname: str, site_relative: str) -> str:
    url = f"https://graph.microsoft.com/v1.0/sites/{hostname}:/{site_relative}"
    resp = requests.get(url, headers={"Authorization": f"Bearer {token}"})
    resp.raise_for_status()
    return resp.json()["id"]


def get_drive_id(token: str, site_id: str, folder_path: str) -> tuple[str, str]:
    top_folder = folder_path.split("/")[0]
    sub_folder = "/".join(folder_path.split("/")[1:])

    # ชื่อ alias ที่ SharePoint ใช้แทนกัน
    DRIVE_NAME_ALIASES = {
        "shared documents": ["documents", "เอกสาร", "shared documents"],
    }

    candidates = DRIVE_NAME_ALIASES.get(top_folder.lower(), [top_folder.lower()])

    url = f"https://graph.microsoft.com/v1.0/sites/{site_id}/drives"
    resp = requests.get(url, headers={"Authorization": f"Bearer {token}"})
    resp.raise_for_status()

    drives = resp.json()["value"]
    for drive in drives:
        if drive["name"].lower() in candidates:
            return drive["id"], sub_folder

    names = [d["name"] for d in drives]
    raise RuntimeError(
        f"ไม่พบ drive ที่ตรงกับ '{top_folder}' ใน site\n"
        f"Drive ที่มี: {names}"
    )


def upload_image(token: str, drive_id: str, folder: str, image_path: str) -> str:
    """อัปโหลดไฟล์ และคืน sharing URL"""
    file_path  = Path(image_path)
    file_bytes = file_path.read_bytes()

    # PUT upload (< 4MB)
    upload_url = (
        f"https://graph.microsoft.com/v1.0"
        f"/drives/{drive_id}/root:/{folder}/{file_path.name}:/content"
    )
    headers = {
        "Authorization": f"Bearer {token}",
        "Content-Type": "application/octet-stream",
    }
    resp = requests.put(upload_url, headers=headers, data=file_bytes)
    resp.raise_for_status()
    item_id = resp.json()["id"]

    # สร้าง sharing link
    share_url = (
        f"https://graph.microsoft.com/v1.0"
        f"/drives/{drive_id}/items/{item_id}/createLink"
    )
    body = {"type": "view", "scope": "organization"}
    resp = requests.post(
        share_url,
        headers={**headers, "Content-Type": "application/json"},
        json=body,
    )
    resp.raise_for_status()
    return resp.json()["link"]["webUrl"]


def send_to_teams(message: str, image_url: str | None = None) -> None:
    payload = {"message": message}
    if image_url:
        payload["image_url"] = image_url  # ใส่เฉพาะตอนมีค่า

    resp = requests.post(
        WEBHOOK_URL,
        headers={"Content-Type": "application/json"},
        data=json.dumps(payload),
    )
    resp.raise_for_status()
    print(f"✅ Sent to Teams | status: {resp.status_code}")


def send_teams_message_with_image(message: str, image_path: str | None = None) -> None:
    image_url = None

    if image_path:
        print(f"🔑 Getting token...")
        token = get_access_token()

        print(f"🔍 Resolving site & drive from:\n   {SITE_PATH}")
        hostname, site_relative, folder_path = parse_site_path(SITE_PATH)
        site_id  = get_site_id(token, hostname, site_relative)
        drive_id, sub_folder = get_drive_id(token, site_id, folder_path)

        print(f"   site_id  : {site_id}")
        print(f"   drive_id : {drive_id}")
        print(f"   folder   : {sub_folder or '(root)'}")

        print(f"📤 Uploading: {image_path}")
        image_url = upload_image(token, drive_id, sub_folder, image_path)
        print(f"🔗 URL: {image_url}")

    send_to_teams(message, image_url)


# ─── ใช้งาน ───────────────────────────────────────────────
if __name__ == "__main__":


    # send_to_teams("Hello, Teams!")

    
    send_teams_message_with_image(
        message="รายงานประจำวัน 📊",
        image_path=r"D:\Download\0001.jpg",
    )
    