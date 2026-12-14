from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.edge.service import Service as EdgeService
from selenium.common.exceptions import TimeoutException, SessionNotCreatedException
import re
import subprocess
import zipfile
import urllib.request
import os
import time
import shutil
import glob
from datetime import datetime
import sys

EIP_USER = os.environ.get("EIP_USER", "")
EIP_PASS = os.environ.get("EIP_PASS", "")
if not EIP_USER or not EIP_PASS:
    sys.exit("❌ 請先設定環境變數 EIP_USER / EIP_PASS（例：setx EIP_USER 帳號、setx EIP_PASS 密碼，重開終端機生效）")

# ===============================
# 時間與資料夾設定
# ===============================
yyyymm = datetime.now().strftime("%Y%m")

# Edge 實際下載位置（IM 保留）
download_path = r"D:\flask2\IM"

# Synology 同步位置（複製一份）
synology_im_path = r"D:\SynologyDrive\TOSHIBA\HL\保養\IM"

os.makedirs(download_path, exist_ok=True)
os.makedirs(synology_im_path, exist_ok=True)

# 檔案樣式
pos_pattern = os.path.join(download_path, f"{yyyymm}_HL_Maintain_Report*.xlsx")
mfp_pattern = os.path.join(download_path, f"{yyyymm}_Service_Count_Report*.xlsx")

pos_final = os.path.join(download_path, f"{yyyymm}_HL_Maintain_Report.xlsx")
mfp_final = os.path.join(download_path, f"{yyyymm}_Service_Count_Report.xlsx")

pos_synology = os.path.join(synology_im_path, f"{yyyymm}_HL_Maintain_Report.xlsx")
mfp_synology = os.path.join(synology_im_path, f"{yyyymm}_Service_Count_Report.xlsx")

# ===============================
# Edge 選項
# ===============================
options = webdriver.EdgeOptions()
options.use_chromium = True
options.add_experimental_option("prefs", {
    "download.default_directory": download_path,
    "download.prompt_for_download": False,
    "download.directory_upgrade": True,
    "safebrowsing.enabled": True
})
# 穩定性優化與憑證參數
options.add_argument('--disable-gpu')
options.add_argument('--no-sandbox')
options.add_argument('--ignore-certificate-errors')   # 略過 SSL 憑證錯誤
options.add_argument('--allow-insecure-localhost')  # 允許不安全的本地連線


# ===============================
# Edge 驅動版本自動對齊（Edge 自動更新後，驅動版本不符就會無法啟動）
# ===============================
def _edge_version():
    """讀取已安裝的 Edge 版本，例如 159.0.4402.55；讀不到回傳 None。"""
    try:
        import winreg
        for root, key in ((winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Edge\BLBeacon"),
                          (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\WOW6432Node\Microsoft\Edge\BLBeacon"),
                          (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Edge\BLBeacon")):
            try:
                with winreg.OpenKey(root, key) as k:
                    v = winreg.QueryValueEx(k, "version")[0]
                    if re.fullmatch(r"\d+(\.\d+){3}", v): return v
            except OSError:
                pass
    except ImportError:
        pass
    for base in (r"C:\Program Files (x86)\Microsoft\Edge\Application", r"C:\Program Files\Microsoft\Edge\Application"):
        if os.path.isdir(base):
            vs = [d for d in os.listdir(base) if re.fullmatch(r"\d+(\.\d+){3}", d)]
            if vs: return max(vs, key=lambda x: tuple(map(int, x.split("."))))
    return None


def _driver_version(path):
    try:
        out = subprocess.run([path, "--version"], capture_output=True, text=True, timeout=15).stdout
        m = re.search(r"(\d+\.\d+\.\d+\.\d+)", out); return m.group(1) if m else None
    except Exception:
        return None


def ensure_edge_driver(path):
    """驅動主版本與 Edge 不同時，自動從微軟官方下載相同版本的驅動並替換（舊檔備份為 .bak）。"""
    ev = _edge_version(); dv = _driver_version(path) if os.path.exists(path) else None
    print(f"Edge 版本：{ev or '讀取不到'}；驅動版本：{dv or '沒有驅動'}")
    if ev and dv and ev.split(".")[0] == dv.split(".")[0]: return
    if not ev:
        print("⚠️ 讀不到 Edge 版本，略過驅動檢查"); return
    url = f"https://msedgedriver.microsoft.com/{ev}/edgedriver_win64.zip"
    print(f"🔄 下載對應版本的 Edge 驅動：{url}")
    try:
        os.makedirs(os.path.dirname(path), exist_ok=True)
        tmp = path + ".download.zip"
        with urllib.request.urlopen(url, timeout=120) as r, open(tmp, "wb") as f: shutil.copyfileobj(r, f)
        with zipfile.ZipFile(tmp) as z:
            name = next(n for n in z.namelist() if n.lower().endswith("msedgedriver.exe"))
            data = z.read(name)
        if os.path.exists(path): shutil.copy2(path, path + ".bak")
        with open(path, "wb") as f: f.write(data)
        os.remove(tmp)
        print(f"✅ Edge 驅動已更新為 {_driver_version(path) or ev}")
    except Exception as e:
        print(f"⚠️ 自動下載驅動失敗：{e}")
        print(f"   可手動下載 {url}，解壓縮後把 msedgedriver.exe 放到 {path}")

failures = []

try:
    # 使用本地指定的離線 msedgedriver
    driver_path = r"D:\tools\msedgedriver.exe"
    ensure_edge_driver(driver_path)
    try:
        driver = webdriver.Edge(service=EdgeService(driver_path), options=options)
    except SessionNotCreatedException as e:
        # 版本還是對不上（例如無法下載）→ 改用 Selenium 內建的驅動管理再試一次
        print(f"⚠️ 本機驅動無法啟動 Edge，改用 Selenium 自動管理驅動再試一次（{str(e).splitlines()[0]}）")
        driver = webdriver.Edge(options=options)
    wait = WebDriverWait(driver, 30)

    # ===============================
    # 登入
    # ===============================
    driver.get("https://eip.toshibatec.com.tw/Main.aspx")
    wait.until(EC.presence_of_element_located((By.NAME, "AccountID"))).send_keys(EIP_USER)
    driver.find_element(By.NAME, "PassWord").send_keys(EIP_PASS)
    driver.find_element(By.NAME, "login_SubmitBtn").click()

    # ===============================
    # 進入系統
    # ===============================
    wait.until(EC.element_to_be_clickable((By.XPATH, '//td[text()="內部系統"]'))).click()
    time.sleep(1)
    wait.until(EC.element_to_be_clickable((By.XPATH, '//td[contains(text(),"EIP 分析系統")]'))).click()
    time.sleep(3)

    driver.switch_to.window(driver.window_handles[-1])
    driver.refresh()
    wait.until(EC.title_contains("台芝技術服務分析系統"))

    # ==================================================
    # POS 服務工作統計表 (含查無資料重試機制)
    # ==================================================
    while True:
        driver.switch_to.default_content()
        wait.until(EC.element_to_be_clickable((By.LINK_TEXT, "服務資料查詢"))).click()
        time.sleep(1)
        wait.until(EC.element_to_be_clickable((By.LINK_TEXT, "POS服務工作統計表"))).click()
        driver.switch_to.frame("iframe")
        time.sleep(2)

        if "Warning: mysql" in driver.page_source:
            raise Exception("Warning: mysql detected")

        wait.until(EC.element_to_be_clickable(
            (By.XPATH, '//option[contains(text(),"萊爾富")]'))).click()
        time.sleep(0.5)
        wait.until(EC.element_to_be_clickable(
            (By.XPATH, '//option[contains(text(),"新北勤務一部")]'))).click()

        driver.find_element(By.XPATH, '//input[@type="submit" and @value="查詢"]').click()
        time.sleep(2)

        # 檢查是否出現「查無資料」
        if "查無資料" in driver.page_source:
            print("⚠️ POS 查詢結果顯示「查無資料」，正在返回重新執行...")
            driver.switch_to.default_content()
            try:
                driver.execute_script("if(typeof(back) === 'function'){ back(); } else { window.history.back(); }")
            except Exception:
                pass
            time.sleep(2)
            continue
        else:
            wait.until(EC.presence_of_element_located(
                (By.XPATH, '//input[@type="submit" and @value="匯出成EXCEL"]')))
            break

    # 刪除舊檔
    for f in glob.glob(pos_pattern):
        os.remove(f)

    driver.find_element(By.XPATH, '//input[@type="submit" and @value="匯出成EXCEL"]').click()

    # 偵測下載是否完成
    downloaded_pos = None
    for _ in range(30):
        files = glob.glob(pos_pattern)
        files = [f for f in files if not f.endswith('.crdownload')]
        if files:
            downloaded_pos = max(files, key=os.path.getctime)
            break
        time.sleep(1)

    if downloaded_pos:
        shutil.move(downloaded_pos, pos_final)
        try:
            shutil.copy2(pos_final, pos_synology)
        except Exception as e:
            print(f"⚠️ POS 複製至 Synology 失敗：{e}")

        print("✅ POS 報表完成")
        print(f"   IM：{pos_final}")
        print(f"   Synology：{pos_synology}")
    else:
        print("❌ POS 報表未下載完成")
        failures.append("POS")

    # ==================================================
    # 強力返回主選單機制
    # ==================================================
    print("🔄 正在嘗試返回主選單...")
    driver.switch_to.default_content()
    time.sleep(1)

    try:
        WebDriverWait(driver, 5).until(EC.element_to_be_clickable((By.ID, "back"))).click()
        print("▶️ 透過 ID 成功點擊返回")
    except Exception:
        try:
            back_btn = WebDriverWait(driver, 5).until(
                EC.element_to_be_clickable((By.XPATH, '//input[@value="返回" or @value="回上一頁" or contains(@value,"回")]'))
            )
            back_btn.click()
            print("▶️ 透過 XPATH 中文按鈕成功點擊返回")
        except Exception:
            try:
                driver.execute_script("if(typeof(back) === 'function'){ back(); } else { window.history.back(); }")
                print("▶️ 透過 JavaScript 強制返回成功")
            except Exception as e:
                print(f"❌ 所有返回方法皆失敗，錯誤資訊: {e}")
                driver.get("https://eip.toshibatec.com.tw/Main.aspx")
                time.sleep(3)

    time.sleep(2)

    # ==================================================
    # MFP 勤務工作統計表 (含查無資料重試機制)
    # ==================================================
    while True:
        driver.switch_to.default_content()
        wait.until(EC.element_to_be_clickable((By.LINK_TEXT, "服務資料查詢"))).click()
        time.sleep(1)
        wait.until(EC.element_to_be_clickable((By.LINK_TEXT, "勤務工作統計表"))).click()
        driver.switch_to.frame("iframe")
        time.sleep(2)

        if "Warning: mysql" in driver.page_source:
            raise Exception("Warning: mysql detected")

        wait.until(EC.element_to_be_clickable(
            (By.XPATH, '//option[contains(text(),"新北勤務一部")]'))).click()

        driver.find_element(By.XPATH, '//input[@type="submit" and @value="查詢"]').click()
        time.sleep(2)

        # 檢查是否出現「查無資料」
        if "查無資料" in driver.page_source:
            print("⚠️ MFP 查詢結果顯示「查無資料」，正在返回重新執行...")
            driver.switch_to.default_content()
            try:
                driver.execute_script("if(typeof(back) === 'function'){ back(); } else { window.history.back(); }")
            except Exception:
                pass
            time.sleep(2)
            continue
        else:
            wait.until(EC.presence_of_element_located(
                (By.XPATH, '//input[@type="submit" and @value="匯出成EXCEL"]')))
            break

    for f in glob.glob(mfp_pattern):
        os.remove(f)

    driver.find_element(By.XPATH, '//input[@type="submit" and @value="匯出成EXCEL"]').click()

    # 偵測下載是否完成
    downloaded_mfp = None
    for _ in range(30):
        files = glob.glob(mfp_pattern)
        files = [f for f in files if not f.endswith('.crdownload')]
        if files:
            downloaded_mfp = max(files, key=os.path.getctime)
            break
        time.sleep(1)

    if downloaded_mfp:
        shutil.move(downloaded_mfp, mfp_final)
        try:
            shutil.copy2(mfp_final, mfp_synology)
        except Exception as e:
            print(f"⚠️ MFP 複製至 Synology 失敗：{e}")

        print("✅ MFP 報表完成")
        print(f"   IM：{mfp_final}")
        print(f"   Synology：{mfp_synology}")
    else:
        print("❌ MFP 報表未下載完成")
        failures.append("MFP")

    driver.quit()
    if failures:
        print(f"❌ 下載失敗項目：{', '.join(failures)}")
        sys.exit(1)

except Exception as e:
    print(f"❌ 發生錯誤：{e}")
    if 'driver' in locals():
        driver.quit()
    sys.exit(1)
