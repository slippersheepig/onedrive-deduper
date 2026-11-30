import os
import sys

import requests
import msal

CLIENT_ID = os.getenv("CLIENT_ID")
SHAREPOINT_HOST = os.getenv("SHAREPOINT_HOST")
SHAREPOINT_SITE = os.getenv("SHAREPOINT_SITE", "")
# 支持逗号分隔的多文件夹，例如: "/图片,/视频"
TARGET_FOLDERS = os.getenv("TARGET_FOLDERS", "/图片")
DRY_RUN = os.getenv("DRY_RUN", "true").lower() == "true"
TG_BOT_TOKEN = os.getenv("TG_BOT_TOKEN", "")
TG_CHAT_ID = os.getenv("TG_CHAT_ID", "")

# 固定的 MSAL 配置
AUTHORITY = "https://login.microsoftonline.com/common"
SCOPES = ["Files.ReadWrite.All"]
CACHE_FILE = "/app/data/token_cache.json"
# 所有 HTTP 请求的超时时间（秒），避免网络异常时进程无限挂起
REQUEST_TIMEOUT = 30

# 文件类型分类表：去重统计时按扩展名归类（小写）
FILE_TYPE_MAP = {
    "图片": {".jpg", ".jpeg", ".png", ".gif", ".bmp", ".webp", ".heic", ".tiff", ".svg"},
    "视频": {".mp4", ".mov", ".avi", ".mkv", ".wmv", ".flv", ".webm", ".m4v", ".mpg", ".mpeg", ".3gp", ".ts"},
    "音频": {".mp3", ".wav", ".flac", ".aac", ".ogg", ".m4a", ".wma"},
    "文档": {".pdf", ".doc", ".docx", ".xls", ".xlsx", ".ppt", ".pptx", ".txt", ".md", ".csv", ".rtf"},
    "压缩包": {".zip", ".rar", ".7z", ".tar", ".gz", ".bz2", ".iso"},
}


def get_file_type(file_name):
    """根据扩展名返回文件类别（图片/视频/音频/文档/压缩包/其他）。"""
    ext = os.path.splitext(file_name)[1].lower()
    for type_name, ext_set in FILE_TYPE_MAP.items():
        if ext in ext_set:
            return type_name
    return "其他"


def format_size(size_bytes):
    """按大小自适应单位（B/KB/MB/GB）。"""
    if size_bytes >= 1024 ** 3:
        return f"{size_bytes / 1024 ** 3:.2f} GB"
    if size_bytes >= 1024 ** 2:
        return f"{size_bytes / 1024 ** 2:.2f} MB"
    if size_bytes >= 1024:
        return f"{size_bytes / 1024:.2f} KB"
    return f"{size_bytes} B"


def send_tg_msg(text):
    if TG_BOT_TOKEN and TG_CHAT_ID:
        url = f"https://api.telegram.org/bot{TG_BOT_TOKEN}/sendMessage"
        try:
            requests.post(url, json={"chat_id": TG_CHAT_ID, "text": text}, timeout=REQUEST_TIMEOUT)
            print(f"Telegram 推送: {text}")
        except requests.RequestException as e:
            print(f"[警告] Telegram 推送失败: {e}")


def load_cache():
    cache = msal.SerializableTokenCache()
    if os.path.exists(CACHE_FILE):
        with open(CACHE_FILE, "r") as f:
            cache.deserialize(f.read())
    return cache


def save_cache(cache):
    if cache.has_state_changed:
        os.makedirs(os.path.dirname(CACHE_FILE), exist_ok=True)
        with open(CACHE_FILE, "w") as f:
            f.write(cache.serialize())


def get_access_token():
    cache = load_cache()
    app = msal.PublicClientApplication(CLIENT_ID, authority=AUTHORITY, token_cache=cache)

    accounts = app.get_accounts()
    if accounts:
        result = app.acquire_token_silent(SCOPES, account=accounts[0])
        if result and "access_token" in result:
            save_cache(cache)
            return result["access_token"]

    flow = app.initiate_device_flow(scopes=SCOPES)
    if "user_code" not in flow:
        raise Exception("无法初始化设备流认证。")

    print("=" * 50)
    print(flow["message"])
    print("=" * 50)
    sys.stdout.flush()

    result = app.acquire_token_by_device_flow(flow)
    if "access_token" in result:
        save_cache(cache)
        return result["access_token"]
    else:
        raise Exception(f"认证失败: {result.get('error_description')}")


def get_drive_id(access_token):
    headers = {"Authorization": f"Bearer {access_token}"}
    if SHAREPOINT_HOST:
        # Graph 站点寻址格式: /sites/{host}:/{站点相对路径}:/drive
        # 兼容 "/sites/MySite"、":/sites/MySite"、"sites/MySite" 等写法，统一归一化处理
        site_path = SHAREPOINT_SITE.strip().strip(":").strip("/")
        if site_path:
            base_url = f"https://graph.microsoft.com/v1.0/sites/{SHAREPOINT_HOST}:/{site_path}:/drive"
        else:
            base_url = f"https://graph.microsoft.com/v1.0/sites/{SHAREPOINT_HOST}/drive"
    else:
        base_url = "https://graph.microsoft.com/v1.0/me/drive"

    drive_res = requests.get(base_url, headers=headers, timeout=REQUEST_TIMEOUT).json()
    if "error" in drive_res:
        raise Exception(f"获取 Drive 失败: {drive_res['error']['message']}")
    return drive_res["id"]


def get_folder_ids(access_token, drive_id):
    headers = {"Authorization": f"Bearer {access_token}"}
    folder_list = [f.strip() for f in TARGET_FOLDERS.split(",") if f.strip()]
    folder_ids = []

    for path in folder_list:
        if not path.startswith("/"):
            path = "/" + path
        folder_url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/root:{path}"
        res = requests.get(folder_url, headers=headers, timeout=REQUEST_TIMEOUT).json()
        if "error" in res:
            print(f"[警告] 无法获取目录 '{path}': {res['error']['message']}")
            continue
        folder_ids.append((path, res["id"]))

    return folder_ids


def scan_and_dedupe(access_token, drive_id, folder_name, folder_id):
    print(f"\n---> 开始扫描目录: {folder_name}")
    headers = {"Authorization": f"Bearer {access_token}"}

    hash_dict = {}
    deleted_count = 0
    saved_size = 0
    total_scanned = 0
    type_stats = {}

    def process_folder(current_folder_id, current_path):
        nonlocal deleted_count, saved_size, total_scanned
        url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{current_folder_id}/children?$select=id,name,file,folder,size"

        while url:
            res = requests.get(url, headers=headers, timeout=REQUEST_TIMEOUT).json()
            if "value" not in res:
                error_msg = res.get("error", {}).get("message", "未知错误")
                print(f"[警告] 获取目录列表失败 ({current_path}): {error_msg}")
                break

            for item in res["value"]:
                item_name = item["name"]
                item_id = item["id"]
                full_path = f"{current_path}/{item_name}"

                if "folder" in item:
                    process_folder(item_id, full_path)

                elif "file" in item:
                    total_scanned += 1
                    hashes = item["file"].get("hashes", {})
                    file_hash = hashes.get("sha1Hash") or hashes.get("quickXorHash")
                    file_size = item.get("size", 0)

                    if not file_hash:
                        print(f"[警告] 文件缺少 Hash 属性跳过: {full_path}")
                        continue

                    dict_key = f"{file_hash}_{file_size}"

                    if dict_key in hash_dict:
                        file_type = get_file_type(item_name)
                        print(f"[发现重复] [{file_type}] {full_path}")
                        print(f"  -> 原文件保留: {hash_dict[dict_key]}")

                        if not DRY_RUN:
                            del_url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{item_id}"
                            resp = requests.delete(del_url, headers=headers, timeout=REQUEST_TIMEOUT)
                            if resp.status_code in (200, 204):
                                print("  -> 已移入回收站")
                            else:
                                print(f"  -> [错误] 删除失败 (HTTP {resp.status_code}): {full_path}")
                                continue

                        deleted_count += 1
                        saved_size += file_size
                        stats = type_stats.setdefault(file_type, {"count": 0, "size": 0})
                        stats["count"] += 1
                        stats["size"] += file_size
                    else:
                        hash_dict[dict_key] = full_path

            url = res.get("@odata.nextLink")

    process_folder(folder_id, folder_name)
    print(f"---> 目录 {folder_name} 扫描结束，共遍历了 {total_scanned} 个实体文件。")
    return deleted_count, saved_size, type_stats


def build_summary_msg(total_count, total_size, type_stats):
    """生成含分类明细的汇总消息（控制台与 Telegram 共用）。"""
    msg = (
        "SharePoint 清理完成。\n"
        f"状态: {'空跑测试' if DRY_RUN else '真实执行'}\n"
        f"发现并清理: {total_count} 个文件\n"
        f"释放空间: {format_size(total_size)}"
    )
    if type_stats:
        ordered = [t for t in FILE_TYPE_MAP if t in type_stats]
        if "其他" in type_stats:
            ordered.append("其他")
        details = "\n".join(
            f"  - {t}: {type_stats[t]['count']} 个 ({format_size(type_stats[t]['size'])})"
            for t in ordered
        )
        msg += f"\n分类明细:\n{details}"
    return msg


def main():
    if not CLIENT_ID:
        print("缺少环境变量: CLIENT_ID")
        return

    print(f"启动扫描... (DRY_RUN={DRY_RUN})")
    try:
        token = get_access_token()
        drive_id = get_drive_id(token)
        folders_to_scan = get_folder_ids(token, drive_id)

        if not folders_to_scan:
            print("没有找到任何有效的目标文件夹，请检查 TARGET_FOLDERS 配置。")
            return

        total_count = 0
        total_size = 0
        total_type_stats = {}

        for folder_name, folder_id in folders_to_scan:
            count, size, type_stats = scan_and_dedupe(token, drive_id, folder_name, folder_id)
            total_count += count
            total_size += size
            for type_name, stats in type_stats.items():
                agg = total_type_stats.setdefault(type_name, {"count": 0, "size": 0})
                agg["count"] += stats["count"]
                agg["size"] += stats["size"]

        msg = build_summary_msg(total_count, total_size, total_type_stats)
        print(f"\n{msg}")

        send_tg_msg(msg)

    except Exception as e:
        err_msg = f"去重脚本执行异常: {str(e)}"
        print(err_msg)
        send_tg_msg(err_msg)


if __name__ == "__main__":
    main()
