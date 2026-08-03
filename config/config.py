import os
import sys
from dotenv import load_dotenv

# ---------------------------------------------------------
# 1. สร้าง Class ย่อยไว้ด้านนอก (เพื่อให้ IDE มองเห็นง่ายและเป็นระเบียบ)
# ---------------------------------------------------------
class SPConfig:
    def __init__(self):
        self.tenant_id = os.getenv("SP_TENANT_ID", "").strip()
        self.client_id = os.getenv("SP_CLIENT_ID", "").strip()
        self.client_secret = os.getenv("SP_CLIENT_SECRET", "").strip()
        self.server_url = os.getenv("SP_SERVER_URL", "").strip()
        self.listname = os.getenv("SP_LISTNAME", "").strip()
        self.key_column = os.getenv("SP_KEYCOLUMN", "").strip()
        self.file_url = os.getenv("SP_FILE_URL", "").strip()

# ---------------------------------------------------------
# 2. Class หลักสำหรับจัดการ Environment
# ---------------------------------------------------------
class AppConfig:
    def __init__(self):
        self._load_env()
        
        # นำ Class ย่อยมาสร้างเป็น Object ในนี้
        self.sp = SPConfig()

    def _load_env(self):
        # ค้นหาตำแหน่งไฟล์
        if getattr(sys, 'frozen', False): base_dir = os.path.dirname(sys.executable)
        else: base_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

        env_path = os.path.join(base_dir, '.env')

        # โหลดค่าจาก .env พร้อมบังคับ override=True
        load_dotenv(dotenv_path=env_path, override=True)


# ---------------------------------------------------------
# 3. สร้าง Instance ตัวกลาง (Singleton) ไว้เรียกใช้
# ---------------------------------------------------------
config = AppConfig()