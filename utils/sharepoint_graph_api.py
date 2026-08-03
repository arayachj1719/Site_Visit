import io
import math
import time
import logging
import requests
import pandas as pd
from tqdm import tqdm
from urllib.parse import urlparse, unquote
from datetime import datetime
from msal import ConfidentialClientApplication
from concurrent.futures import ThreadPoolExecutor, as_completed

logger = logging.getLogger(__name__)


class SharePointGraphAPI:

    def __init__(self, sp_config):
        self.config = sp_config
        self.tenant_id = sp_config.tenant_id
        self.client_id = sp_config.client_id
        self.client_secret = sp_config.client_secret
        self.server_url = sp_config.server_url
        self.listname = sp_config.listname
        self.key_column = sp_config.key_column
        self.file_url = sp_config.file_url

        parsed_url = urlparse(self.server_url)
        self.hostname = parsed_url.netloc
        self.site_path = parsed_url.path
        self.headers = None
        self.session = None  # ✅ [1] เปลี่ยนจาก requests ตรงๆ → Session

        # ⚡ Tuning Parameters
        self.batch_size = 20          # Graph API hard limit ต่อ 1 batch
        self.max_workers = 2          # จำนวน thread ที่ยิงพร้อมกัน  
        self.max_retries = 7          # จำนวน retry ต่อ 1 batch
        self.base_delay = 0.5        # delay
        self.batch_endpoint = "https://graph.microsoft.com/v1.0/$batch"

    # ================================================================
    #  CONNECT — ใช้ requests.Session() เพื่อ reuse TCP connection
    # ================================================================
    def connect(self) -> bool:
        """เชื่อมต่อและดึง Access Token จาก Azure AD พร้อมสร้าง Session"""
        try:
            # logger.info("🔄 กำลังขอ Access Token (Graph API)...")
            app = ConfidentialClientApplication(
                client_id=self.client_id,
                client_credential=self.client_secret,
                authority=f"https://login.microsoftonline.com/{self.tenant_id}",
            )
            result = app.acquire_token_for_client(
                scopes=["https://graph.microsoft.com/.default"]
            )

            if result and "access_token" in result:
                token = result["access_token"]
                self.headers = {
                    "Authorization": f"Bearer {token}",
                    "Content-Type": "application/json",
                }

                # ✅ สร้าง Session ครั้งเดียว reuse ตลอด
                self.session = requests.Session()
                self.session.headers.update(self.headers)

                # ทดสอบ Site Access
                test_url = (
                    f"https://graph.microsoft.com/v1.0/sites/"
                    f"{self.hostname}:{self.site_path}?$select=displayName"
                )
                test_resp = self.session.get(test_url, timeout=15)

                if test_resp.status_code == 200:
                    site_name = test_resp.json().get("displayName", "Unknown")
                    logger.info(f"✅ Authentication successful. Web title : {site_name}")
                    return True
                else:
                    raise Exception(
                        f"Site Access failed: {test_resp.status_code} - {test_resp.text}"
                    )
            else:
                raise Exception(f"Authentication failed: {(result or {}).get('error_description')}")

        except Exception as e:
            logger.error(f"❌ Authentication failed Exception: {e}")
            self.headers = None
            self.session = None
            raise

    # ================================================================
    #  CORE: Adaptive Batch Sender + Retry + Throttle Handling
    # ================================================================
    def _send_batch_with_retry(self, batch_requests, batch_label=""):
        """
        ส่ง batch request 1 ชุด พร้อม:
        - Exponential Backoff Retry
        - Adaptive Throttling (429 handling) ทั้ง HTTP-level และ Item-level
        - sleep น้อยมากถ้าไม่โดน throttle

        Returns: (success_count, fail_count, failed_details)
        """
        if self.session is None:
            raise RuntimeError("❌ Session is None. Please call connect() first.")

        success_count = 0
        fail_count = 0
        failed_details = []
        pending_requests = list(batch_requests)  # ✅ track เฉพาะ item ที่ยังไม่สำเร็จ

        for attempt in range(1, self.max_retries + 1):
            try:
                resp = self.session.post(
                    self.batch_endpoint,
                    json={"requests": pending_requests},
                    timeout=60,
                )

                # ✅ HTTP 200 — ตรวจสอบ status แต่ละ item
                if resp.status_code == 200:
                    throttled_requests = []  # ✅ item ที่โดน 429 ต้อง retry

                    for r in resp.json().get("responses", []):
                        status = r.get("status", 999)

                        if status == 429:
                            # ✅ Item-level 429 → เก็บไว้ retry
                            item_id = r.get("id")
                            original = next(
                                (req for req in pending_requests if req["id"] == item_id),
                                None,
                            )
                            if original:
                                throttled_requests.append(original)

                        elif str(status).startswith(("4", "5")):
                            fail_count += 1
                            failed_details.append(r)
                            error_body = r.get("body", {})
                            error_msg = error_body.get("error", {}).get("message", "no message")
                            logger.error(
                                f"❌ Batch item error {batch_label} "
                                f"ID {r.get('id')}: status={status} | {error_msg}"
                            )
                        else:
                            success_count += 1

                    # ✅ มี item โดน throttle → retry เฉพาะ item นั้น
                    if throttled_requests:
                        retry_after = int(resp.headers.get("Retry-After", 5))
                        logger.warning(
                            f"⏳ {len(throttled_requests)} item(s) throttled {batch_label}, "
                            f"attempt {attempt}/{self.max_retries}, "
                            f"waiting {retry_after}s..."
                        )
                        time.sleep(retry_after)
                        pending_requests = throttled_requests  # ✅ วนลูปแค่ item ที่โดน
                        continue

                    # ✅ ไม่มี throttle → เสร็จสมบูรณ์
                    # แทนที่ time.sleep(self.base_delay) บรรทัด 159
                    if attempt > 1:
                        # เพิ่งโดน throttle → พัก 2 วินาที
                        time.sleep(2.0)
                    else:
                        time.sleep(self.base_delay)
                    return success_count, fail_count, failed_details

                # ⚠️ HTTP-level 429 — ทั้ง batch โดน throttle
                elif resp.status_code == 429:
                    retry_after = int(resp.headers.get("Retry-After", 5))
                    logger.warning(
                        f"⏳ Throttled {batch_label}! "
                        f"Attempt {attempt}/{self.max_retries}, "
                        f"waiting {retry_after}s..."
                    )
                    time.sleep(retry_after)
                    continue

                # ❌ Server Error (5xx) — retry ด้วย exponential backoff
                elif resp.status_code >= 500:
                    backoff = 2 ** attempt
                    logger.warning(
                        f"⚠️ Server error {resp.status_code} {batch_label}, "
                        f"attempt {attempt}/{self.max_retries}, "
                        f"backoff {backoff}s..."
                    )
                    time.sleep(backoff)
                    continue

                else:
                    logger.error(
                        f"❌ Unexpected status {resp.status_code} {batch_label}"
                    )
                    fail_count += len(pending_requests)
                    return success_count, fail_count, failed_details

            except requests.exceptions.Timeout:
                backoff = 2 ** attempt
                logger.warning(
                    f"⏳ Timeout {batch_label}, "
                    f"attempt {attempt}/{self.max_retries}, "
                    f"backoff {backoff}s..."
                )
                time.sleep(backoff)
                continue

            except requests.exceptions.RequestException as e:
                backoff = 2 ** attempt
                logger.warning(
                    f"⚠️ Network error {batch_label}, "
                    f"attempt {attempt}/{self.max_retries}, "
                    f"backoff {backoff}s: {e}"
                )
                time.sleep(backoff)
                continue

        # ❌ หมด retry แล้วยังไม่สำเร็จ
        logger.error(f"❌ Max retries reached {batch_label}")
        fail_count += len(pending_requests)
        return success_count, fail_count, failed_details

    # ================================================================
    #  DELETE ALL ITEMS — Parallel Batch Delete + tqdm Progress Bar
    # ================================================================
    def delete_all_items(self) -> bool:
        """
        ลบข้อมูลทั้งหมดใน SharePoint List
        ⚡ Optimized: Parallel Batch + Adaptive Throttling + Session Reuse + tqdm
        """
        if not self.session:
            logger.error("❌ Session is None. Please call connect() first.")
            return False

        try:
            logger.info(f"🔵 Preparing to delete all data in List : {self.listname}")

            # ======================================================
            #  1. ดึง Item IDs ทั้งหมด (Pagination)
            # ======================================================
            all_item_ids = []
            site_url = (
                f"https://graph.microsoft.com/v1.0/sites/"
                f"{self.hostname}:{self.site_path}:"
            )
            next_url = (
                f"{site_url}/lists/{self.listname}/items"
                f"?$select=id&$top=5000"
            )
            page = 1

            while next_url:
                resp = self.session.get(next_url, timeout=30)
                if resp.status_code == 200:
                    data = resp.json()
                    for item in data.get("value", []):
                        all_item_ids.append(item["id"])
                    next_url = data.get("@odata.nextLink")
                    # logger.info(f"📄 Page {page}: รวมดึงได้ {len(all_item_ids)} IDs")
                    page += 1
                else:
                    logger.error(
                        f"❌ Failed to retrieve ID: {resp.status_code}"
                    )
                    return False

            total_items = len(all_item_ids)
            if total_items == 0:
                logger.info("🟡 No data in List to delete (List is already empty)")
                return True

            logger.info(f"📦 Deleting all data in SharePoint List : {total_items} items...")
            width = len(str(total_items))

            # ======================================================
            #  2. เตรียม Batch Requests ทั้งหมดก่อน
            # ======================================================
            all_batches = []
            for batch_start in range(0, total_items, self.batch_size):
                batch_end = min(batch_start + self.batch_size, total_items)
                batch_chunk = all_item_ids[batch_start:batch_end]
                batch_requests = []
                for j, item_id in enumerate(batch_chunk):
                    item_relative_url = (
                        f"/sites/{self.hostname}:{self.site_path}:"
                        f"/lists/{self.listname}/items/{item_id}"
                    )
                    batch_requests.append({
                        "id": str(batch_start + j + 1),
                        "method": "DELETE",
                        "url": item_relative_url,
                    })
                all_batches.append((batch_start, batch_end, batch_requests))

            # ======================================================
            #  3. ⚡ Parallel Batch Delete ด้วย ThreadPoolExecutor + tqdm
            # ======================================================
            total_deleted = 0
            total_failed = 0

            # ✅ สร้าง tqdm progress bar
            pbar = tqdm(
                total=total_items,
                desc="💫 Deleting",
                unit="item",
                bar_format="{l_bar}{bar:30}{r_bar}",
                ncols=100,
            )

            with ThreadPoolExecutor(max_workers=self.max_workers) as executor:
                future_map = {
                    executor.submit(
                        self._send_batch_with_retry,
                        batch_req,
                        f"[Delete {b_start+1}-{b_end}]",
                    ): (b_start, b_end)
                    for b_start, b_end, batch_req in all_batches
                }

                for future in as_completed(future_map):
                    b_start, b_end = future_map[future]
                    batch_item_count = b_end - b_start

                    try:
                        ok, fail, _ = future.result()
                        total_deleted += ok
                        total_failed += fail
                    except Exception as e:
                        logger.error(
                            f"❌ Batch [{b_start+1}-{b_end}] exception: {e}"
                        )
                        total_failed += batch_item_count

                    # ✅ อัปเดต tqdm progress bar
                    pbar.update(batch_item_count)
                    pbar.set_postfix(
                        {"✅": f" {total_deleted}", "❌": f" {total_failed}"},
                        refresh=True,
                    )


            # ✅ ปิด progress bar
            pbar.close()

            # ✅ บันทึก progress 100% ลง log file
            logger.info(
                f"🔴 Deleted : 100% |{'█' * 30}| {total_items}/{total_items} "
                f"(✅ Deleted : {total_deleted}, ❌ Failed : {total_failed})"
            )

            # ======================================================
            #  4. สรุปผล
            # ======================================================
            # logger.info("=" * 50)
            # logger.info("🎉 Deletion completed!")
            label_w = 9
            width = len(str(total_items))  # ความกว้างตามจำนวนหลักของ total_items
            logger.info(
                f"✅ {'Deleted :':<{label_w}} {total_deleted:>{width}}/{total_items}"
            )
            logger.info(
                f"❌ {'Failed :':<{label_w}} {total_failed:>{width}}/{total_items}"
            )
            logger.info("=" * 50)

            if total_failed > 0:
                logger.warning(
                    f"⚠️ Data deletion failed {total_failed} items"
                )

            return total_failed == 0

        except Exception as e:
            logger.error(f"❌ Error occurred in delete_all_items: {e}")
            return False

    # ================================================================
    #  ADD NEW ITEMS — Parallel Batch Add
    # ================================================================
    
    # ================================================================
    #  ADD NEW ITEMS — Parallel Batch Add + tqdm Progress Bar
    # ================================================================
    def add_new_items(self, new_rows: pd.DataFrame) -> bool:
        """
        เพิ่มข้อมูลใหม่ลง SharePoint List
        ⚡ Optimized: Parallel Batch + Adaptive Throttling + Session Reuse + tqdm
        """
        if not self.session:
            raise Exception("❌ Not connected to Graph API (call connect() first)")

        try:
            items = new_rows.to_dict("records")
            total_items = len(items)
            if total_items == 0:
                logger.info("🟡 No new data to Insert")
                return True

            # ======================================================
            #  1. Clean NaN / None / Inf ออก
            # ======================================================
            cleaned_items = []
            for item in items:
                cleaned = {}
                for k, v in item.items():
                    if v is None:
                        continue
                    elif isinstance(v, float) and (math.isnan(v) or math.isinf(v)):
                        continue
                    else:
                        cleaned[k] = v
                cleaned_items.append(cleaned)

            logger.info(
                f"🔄 Inserting data into SharePoint List "
                f": {total_items} items..."
            )
            width = len(str(total_items))
            list_relative_url = (
                f"/sites/{self.hostname}:{self.site_path}:"
                f"/lists/{self.listname}/items"
            )

            # ======================================================
            #  2. เตรียม Batch Requests ทั้งหมดก่อน
            # ======================================================
            all_batches = []
            for batch_start in range(0, total_items, self.batch_size):
                batch_end = min(batch_start + self.batch_size, total_items)
                batch_chunk = cleaned_items[batch_start:batch_end]
                batch_requests = []
                for j, item_properties in enumerate(batch_chunk):
                    batch_requests.append({
                        "id": str(batch_start + j + 1),
                        "method": "POST",
                        "url": list_relative_url,
                        "body": {"fields": item_properties},
                        "headers": {"Content-Type": "application/json"},
                    })
                all_batches.append((batch_start, batch_end, batch_requests))

            # ======================================================
            #  3. ⚡ Parallel Batch Add ด้วย ThreadPoolExecutor + tqdm
            # ======================================================
            total_added = 0
            total_failed = 0

            # ✅ สร้าง tqdm progress bar (นับเป็น item ไม่ใช่ batch)
            pbar = tqdm(
                total=total_items,
                desc="📤 Inserting",
                unit="item",
                bar_format="{l_bar}{bar:30}{r_bar}",
                ncols=100,
            )

            with ThreadPoolExecutor(max_workers=self.max_workers) as executor:
                future_map = {
                    executor.submit(
                        self._send_batch_with_retry,
                        batch_req,
                        f"[Insert {b_start+1}-{b_end}]",
                    ): (b_start, b_end)
                    for b_start, b_end, batch_req in all_batches
                }

                for future in as_completed(future_map):
                    b_start, b_end = future_map[future]
                    batch_item_count = b_end - b_start

                    try:
                        ok, fail, _ = future.result()
                        total_added += ok
                        total_failed += fail
                    except Exception as e:
                        logger.error(
                            f"❌ Batch [{b_start+1}-{b_end}] exception: {e}"
                        )
                        total_failed += batch_item_count

                    # ✅ อัปเดต tqdm progress bar
                    pbar.update(batch_item_count)
                    pbar.set_postfix(
                        {"✅": f" {total_added}", "❌": f" {total_failed}"},
                        refresh=True,
                    )

            # ✅ ปิด progress bar
            pbar.close()

            # ✅ บันทึก progress 100% ลง log file
            logger.info(
                f"📤 Inserted : 100% |{'█' * 30}| {total_items}/{total_items} "
                f"(✅ Inserted : {total_added}, ❌ Failed : {total_failed})"
            )

            # ======================================================
            #  4. สรุปผล
            # ======================================================
            # logger.info("=" * 50)
            # logger.info("🎉 Inserted Complete!")
            label_w = 11
            width = len(str(total_items))  # ความกว้างตามจำนวนหลักของ total_items
            logger.info(
                f"✅ {'Inserted :':<{label_w}} {total_added:>{width}}/{total_items}"
            )
            logger.info(
                f"❌ {'Failed :':<{label_w}} {total_failed:>{width}}/{total_items}"
            )
            logger.info("=" * 50)

            if total_failed > 0:
                logger.warning(
                    f"⚠️ Data that failed to insert {total_failed} items"
                )

            return True

        except Exception as e:
            logger.error(f"❌ Failed to insert items: {e}")
            raise


    # ================================================================
    #  DOWNLOAD EXCEL
    # ================================================================
    def download_excel_from_sharepoint(self, file_url: str) -> pd.DataFrame:
        """
        ดาวน์โหลดไฟล์ Excel จาก SharePoint แล้วโหลดเข้า pandas DataFrame

        Parameters:
            file_url (str): URL เต็มของไฟล์ Excel บน SharePoint
                            เช่น https://scgo365.sharepoint.com/sites/RFS/Shared%20Documents/Transaction_NEO/NEOSiteVisit_TEST.xlsx

        Returns:
            pd.DataFrame: ข้อมูลจาก Excel ที่โหลดเข้า DataFrame แล้ว
        """
        if not self.headers:
            raise Exception("❌ Not connected to Graph API (call connect() first)")

        try:
            # ============================================================
            # Step 1: ดึง Site ID ก่อน (ใช้ hostname + site_path ที่มีอยู่แล้วใน class)
            # ============================================================
            site_url = f"https://graph.microsoft.com/v1.0/sites/{self.hostname}:{self.site_path}"
            site_resp = requests.get(site_url, headers=self.headers, timeout=15)

            if site_resp.status_code != 200:
                raise Exception(f"Get Site failed: {site_resp.status_code}")

            site_id = site_resp.json().get("id")
            # logger.info(f"✅ Site ID: {site_id}")

            # ============================================================
            # Step 2: แกะ file path จาก URL
            # "Shared Documents" ใน URL = "Shared%20Documents"
            # แต่ใน Graph API drive path ต้องใช้ path ที่อยู่หลัง document library
            # ============================================================
            parsed = urlparse(file_url)
            decoded_path = unquote(parsed.path)
            # decoded_path = /sites/RFS/Shared Documents/Transaction_NEO/NEOSiteVisit_TEST.xlsx

            # หา path หลัง "Shared Documents/"
            doc_lib_marker = "Shared Documents/"
            marker_index = decoded_path.find(doc_lib_marker)

            if marker_index != -1:
                # ไฟล์อยู่ใน default Document Library (Shared Documents)
                file_relative_path = decoded_path[marker_index + len(doc_lib_marker):]
                # file_relative_path = Transaction_NEO/NEOSiteVisit_TEST.xlsx

                # ใช้ drive/root:/{path}:/content
                download_url = (
                    f"https://graph.microsoft.com/v1.0/sites/{site_id}"
                    f"/drive/root:/{file_relative_path}:/content"
                )
            else:
                raise Exception("❌ Shared Documents not found in URL. Please check the URL again")

            # logger.info(f"🔄 กำลังดาวน์โหลดไฟล์ Excel จาก SharePoint : {file_relative_path}")

            # ============================================================
            # Step 3: ดาวน์โหลดไฟล์
            # ============================================================
            resp = requests.get(download_url, headers=self.headers, timeout=60)

            if resp.status_code == 200:
                excel_content = io.BytesIO(resp.content)
                df = pd.read_excel(excel_content, engine="openpyxl")
                logger.info(f"✅ Downloaded {file_relative_path} successfully! Found data with {len(df)} rows , {len(df.columns)} columns")
                return df
            else:
                raise Exception(f"Download failed: {resp.status_code} - {resp.text}")

        except Exception as e:
            logger.error(f"❌ Failed to download Excel: {e}")
            raise


    
    def etl_transform(self, df: pd.DataFrame) -> pd.DataFrame:
        """
        ทำ ETL (Extract-Transform-Load) กับข้อมูลจาก Excel ก่อน import เข้า SharePoint List
        """
        # logger.info(f"🔄 เริ่มทำ ETL Transform... (ข้อมูลเริ่มต้น: {len(df)} แถว)")

        # --- Step 1: ลบแถวที่เป็นค่าว่างทั้งหมด ---
        df = df.dropna(how="all").reset_index(drop=True)

        # --- Step 2: ลบช่องว่างหน้า-หลังของชื่อคอลัมน์ ---
        df.columns = df.columns.str.strip()

        # --- Step 3: ลบช่องว่างหน้า-หลังของข้อมูล string ---
        str_cols = df.select_dtypes(include=["object", "string"]).columns
        for col in str_cols:
            df[col] = df[col].astype(str).str.strip()
            df[col] = df[col].replace("nan", None)

        '''
        # --- Step 4: แปลงคอลัมน์วันที่ให้เป็น ISO format (ถ้ามี) ---
        date_cols = df.select_dtypes(include=["datetime64"]).columns
        for col in date_cols:
            df[col] = df[col].dt.strftime("%Y-%m-%dT%H:%M:%SZ")

        # --- Step 5: ลบ duplicate rows ---
        if self.key_column and self.key_column in df.columns:
            before_dedup = len(df)
            df = df.drop_duplicates(subset=[self.key_column], keep="last").reset_index(drop=True)
            logger.info(f"   🔹 ลบ Duplicate ตาม '{self.key_column}': {before_dedup - len(df)} แถว")
        '''
        # --- Step 6: ลบแถวที่ key_column เป็นค่าว่าง ---
        if self.key_column and self.key_column in df.columns:
            df = df[df[self.key_column].notna()].reset_index(drop=True)

        # ============================================================
        # ✅ Step 7 (ใหม่): แปลง NaN ทั้ง DataFrame ให้เป็น None
        #    เพื่อให้ JSON serialization ไม่ error
        #    - float NaN → None (จะกลายเป็น null ใน JSON)
        #    - ป้องกัน "Out of range float values are not JSON compliant: nan"
        # ============================================================
        df = df.iloc[:, [5, 6, 7, 21, 42, 45, 46, 49, 
                         51, 55, 63, 64, 78, 79, 106, 111]]  # เลือกเฉพาะคอลัมน์ที่ต้องการ (ปรับตามความเหมาะสม)
        
        df.columns = ['InstallationID' , 'Coordinator' , 'InsallationArea' , 'TeamPlan' , 
                      'ProjectName' , 'District' , 'Province' , 'PlanNo' , 'DesignName' , 
                      'InstallType' , 'TeamFinal' , 'TeamStatus' , 'InstallationStatus' , 
                      'HandoverStatus' , 'WorkStatus' , 'WorkType']  # เปลี่ยนชื่อคอลัมน์ให้ตรงกับ SharePoint List (ปรับตามความเหมาะสม)
        
        # ── T: Transform ──────────────────────────────────────────────────────

        # แปลงค่า InstallType
        install_type_map = {
            "เชิงชาย"               : "Fascia",
            "ทรัส"                  : "Truss",
            "มุงหลังคา"              : "Roof",
            "เมทัลรูฟ"               : "Metal Roof",
            "เมทัลรูฟ(Lumax Series)" : "Metal Roof",
            "Re-Roof"              : "Reno",
            "Roof Repair"          : "Reno",
            "Top Up Roof"          : "Reno"
        }

        df["InstallType"] = df["InstallType"].map(install_type_map).fillna(df["InstallType"])

        df = df.where(df.notna(), None)

        logger.info(f"✅ ETL Transformed (Data : {len(df)} rows)")
        return df


    def etl_transform_safety(self, df: pd.DataFrame) -> pd.DataFrame:
        """
        ทำ ETL (Extract-Transform-Load) กับข้อมูลจาก Excel ก่อน import เข้า SharePoint List
        """
        # logger.info(f"🔄 เริ่มทำ ETL Transform... (ข้อมูลเริ่มต้น: {len(df)} แถว)")

        # --- Step 1: ลบแถวที่เป็นค่าว่างทั้งหมด ---
        df = df.dropna(how="all").reset_index(drop=True)

        # --- Step 2: ลบช่องว่างหน้า-หลังของชื่อคอลัมน์ ---
        df.columns = df.columns.str.strip()

        # --- Step 3: ลบช่องว่างหน้า-หลังของข้อมูล string ---
        str_cols = df.select_dtypes(include=["object", "string"]).columns
        for col in str_cols:
            df[col] = df[col].astype(str).str.strip()
            df[col] = df[col].replace("nan", None)

        df = df.where(df.notna(), None)

        logger.info(f"✅ ETL Transformed (Data : {len(df)} rows)")
        return df
        

# =========================================================
# Standalone Testing
# =========================================================
if __name__ == "__main__":

    import sys
    from pathlib import Path
    project_root = Path(__file__).resolve().parent.parent
    sys.path.append(str(project_root))

    from config.config import config

    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s\t%(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
        force=True,
    )
    
    # ============================================================
    # ⚙️ Options
    # ============================================================
    delete_before   = 0   # 1 = ลบข้อมูลเก่าก่อน import, 0 = ไม่ลบ
    insert_new      = 1   

    logger.info("--- เริ่มรันทดสอบไฟล์ sharepoint_automator.py ---")

    sp_bot = SharePointGraphAPI(config.sp)

    if sp_bot.connect():

        # ============================================================
        # Step 1: ลบข้อมูลเก่า (ถ้าเปิด option)
        # ============================================================
        if delete_before:
            # logger.info("🟠 delete_before = 1 → ลบข้อมูลเก่าก่อน import...")
            delete_success = sp_bot.delete_all_items()
            if not delete_success:
                logger.error("❌ ลบข้อมูลไม่สำเร็จ! หยุดทำงาน.")
                sys.exit(1)
        else:
            logger.info("🟠 delete_before = 0 → ข้ามการลบข้อมูลเก่า")

        
        if insert_new:
            
            wait_seconds = 10
            # logger.info(f"⏳ รอ {wait_seconds} วินาที ให้ SharePoint ประมวลผลก่อน import...")
            # time.sleep(wait_seconds)
            
            # logger.info("⏩ insert_new = 1 → นำข้อมูลใหม่เข้าไปแทนที่ข้อมูลเก่า...")

            df = sp_bot.download_excel_from_sharepoint(config.sp.file_url)
            df_clean = sp_bot.etl_transform_safety(df)
            logger.info(f"\n{df_clean.head(5).to_string()}")
            # logger.info(f"\n{df.head(5).to_string()}")

            # === LOAD ===
            # logger.info("=" * 50)
            # logger.info("📤 [LOAD] Import ข้อมูลเข้า SharePoint List...")
            # sp_bot.add_new_items(df_clean)
            sp_bot.add_new_items(df_clean)
        else:
            logger.info("ℹ️ insert_new = 0 → ข้ามการนำข้อมูลใหม่เข้าไป")
            
        
        
        

        
    