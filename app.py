"""
SharePoint Metadata Extractor — Flask Web App (High Speed + Persistent Auth)
============================================================================
Uses RenderListDataAsStream for accuracy and MSAL caching for silent login.
"""

import os, uuid, threading, tempfile, json, atexit, io, zipfile
from datetime import datetime
from urllib.parse import urlparse, quote
from pathlib import Path
from concurrent.futures import ThreadPoolExecutor, as_completed

import msal
import requests
import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment
from flask import Flask, render_template, request, jsonify, send_file

import config

app = Flask(__name__)
app.secret_key = os.urandom(24)

# ─── MSAL & Cache config ─────────────────────────────────────────────────────
MSAL_CLIENT_ID = "9bc3ab49-b65d-410a-85ad-de819febfddc"
MSAL_AUTHORITY  = "https://login.microsoftonline.com/organizations"
CACHE_FILE = os.path.join(tempfile.gettempdir(), "token_cache.bin")

# Initialize global cache
token_cache = msal.SerializableTokenCache()
if os.path.exists(CACHE_FILE):
    token_cache.deserialize(open(CACHE_FILE, "r").read())

def save_cache():
    if token_cache.has_state_changed:
        with open(CACHE_FILE, "w") as f:
            f.write(token_cache.serialize())

atexit.register(save_cache)

# ─── Global State ────────────────────────────────────────────────────────────
_lock = threading.Lock()
_sessions = {}
SESSIONS_FILE = os.path.join(tempfile.gettempdir(), "sessions_data.json")

def _save_sessions():
    try:
        with _lock:
            # Filter to keep only JSON serializable data
            clean_sessions = {}
            for sid, data in _sessions.items():
                # Avoid saving large/temporary data if needed, but for now we save all
                clean_sessions[sid] = data
            with open(SESSIONS_FILE, "w") as f:
                json.dump(clean_sessions, f)
    except: pass

def _load_sessions():
    global _sessions
    try:
        if os.path.exists(SESSIONS_FILE):
            with open(SESSIONS_FILE, "r") as f:
                _sessions = json.load(f)
    except: pass

_load_sessions()
atexit.register(_save_sessions)

# ─── Helpers ─────────────────────────────────────────────────────────────────

def _log(sid, msg, level="info"):
    with _lock:
        if sid in _sessions:
            _sessions[sid]["log"].append({
                "t": datetime.now().strftime("%H:%M:%S"),
                "l": level, "m": msg
            })

def _set(sid, **kw):
    with _lock:
        if sid in _sessions: _sessions[sid].update(kw)

def _get(sid):
    with _lock: return _sessions.get(sid)

def _should_skip(path, site_path, root_folder):
    if not path: return False
    
    # Normalize paths
    path = "/" + path.strip("/").lower()
    site_path = "/" + site_path.strip("/").lower()
    
    # We only care that it's in the correct SITE. 
    # SharePoint sometimes uses 'Shared Documents' as the URL even if the title is 'Documents'.
    if not path.startswith(site_path):
        return True
    
    # Get the part after the site path
    # Example: /sites/MySite/Shared Documents/Folder/file.txt -> Shared Documents/Folder/file.txt
    rel_site_path = path[len(site_path):].strip("/")
    path_parts = rel_site_path.split("/")
    
    if not path_parts: return False
    
    # The first part of path_parts is the Library URL name.
    # We skip items that are in system folders (like Forms) regardless of library name.
    skip_set = {n.lower() for n in config.PACKAGE_FOLDER_NAMES} | {n.lower() for n in config.HIDDEN_FOLDER_NAMES}
    
    # Check if ANY part of the path (after the library name) matches a skip keyword
    # We skip path_parts[0] because that is the library name itself
    for p in path_parts[1:]:
        if p in skip_set: return True
        if config.SKIP_DOT_FOLDERS and p.startswith(".") and len(p) > 1: return True
        
    return False

# ─── High Speed Stream Extraction ────────────────────────────────────────────

def _run_stream_extraction(sid):
    s = _get(sid)
    if not s: return
    _set(sid, status="extracting")
    
    try:
        base_url = s["base_url"]
        site_path = s["site_path"]
        lib_title = s["root_folder"]
        headers = s["headers"]
        site_url = f"{base_url}{site_path}"
        
        _log(sid, f"Verifying access to: {lib_title} ...")
        
        # Check if list exists
        chk_url = f"{site_url}/_api/web/lists/GetByTitle('{quote(lib_title)}')?$select=Title"
        chk = requests.get(chk_url, headers=headers, timeout=30)
        
        if chk.status_code == 404:
            disc_url = f"{site_url}/_api/web/lists?$filter=BaseTemplate eq 101&$select=Title"
            disc = requests.get(disc_url, headers=headers, timeout=30)
            if disc.ok:
                libs = [l["Title"] for l in disc.json()["d"]["results"]]
                msg = f"Library '{lib_title}' not found. Available: {', '.join(libs)}"
            else:
                msg = f"Library '{lib_title}' not found."
            _set(sid, status="error", error_msg=msg)
            return
        
        chk.raise_for_status()
        _log(sid, "Starting high-speed metadata stream ...")
        
        url = f"{site_url}/_api/web/lists/GetByTitle('{quote(lib_title)}')/RenderListDataAsStream"
        payload = {
            "parameters": {
                "RenderOptions": 2,
                "ViewXml": "<View Scope='RecursiveAll'><RowLimit Paged='TRUE'>1000</RowLimit></View>"
            }
        }
        stream_headers = headers.copy()
        stream_headers["Content-Type"] = "application/json;odata=verbose"
        
        records = []
        next_href = ""
        page_count = 0
        site_parts_count = len(site_path.rstrip("/").split("/"))
        
        while True:
            page_count += 1
            page_url = url
            if next_href:
                # next_href is already encoded and starts with ?
                page_url = f"{url}{next_href}"
            
            _log(sid, f"Fetching page {page_count} (1000 items/page) ...")
            resp = requests.post(page_url, headers=stream_headers, json=payload, timeout=300)
            resp.raise_for_status()
            
            try:
                data = resp.json()
            except Exception as e:
                _log(sid, f"CRITICAL: Failed to parse SharePoint response on page {page_count}. The response might be too large or truncated.")
                raise e
                
            rows = data.get("Row", [])
            next_href = data.get("NextHref", "")
            
            _log(sid, f"Page {page_count}: Processing {len(rows)} items...")
            
            for item in rows:
                full_path = item.get("FileRef", "")
                if not full_path: continue
                
                if _should_skip(full_path, site_path, lib_title):
                    continue
                    
                is_folder = item.get("FSObjType") == "1"
                path_parts = full_path.split("/")
                
                size_raw = item.get("FileSizeDisplay") or item.get("SMTotalFileStreamSize") or "0"
                try:
                    size_int = int(size_raw)
                    size_kb = round(size_int / 1024, 2)
                except:
                    size_int = 0
                    size_kb = 0

                records.append({
                    "Type": "Folder" if is_folder else "File",
                    "Name": item.get("FileLeafRef"),
                    "Path": full_path,
                    "Parent Path": "/".join(path_parts[:-1]),
                    "Created": item.get("Created", ""),
                    "Modified": item.get("Modified", ""),
                    "Depth": max(0, len(path_parts) - site_parts_count - 2),
                    "Size (KB)": size_kb
                })
                
                # Update Dashboard Stats
                with _lock:
                    if is_folder:
                        s["folder_count"] += 1
                    else:
                        s["file_count"] += 1
                        try:
                            s["total_size_bytes"] += size_int
                            # Accumulate size into parent folder
                            parent = "/".join(path_parts[:-1])
                            s["folder_sizes"][parent] = s["folder_sizes"].get(parent, 0) + size_int
                        except: pass
                        
                        ext = item.get("FileLeafRef", "").split(".")[-1].lower() if "." in item.get("FileLeafRef", "") else "unknown"
                        s["type_counts"][ext] = s["type_counts"].get(ext, 0) + 1
                    
                    s["records_count"] = len(records)
                    
                    # Better Explorer Sampling (limit 200, prioritize files)
                    if len(s["explorer_sample"]) < 200:
                        if not is_folder or len(s["explorer_sample"]) < 50:
                            s["explorer_sample"].append({"name": item.get("FileLeafRef"), "type": "Folder" if is_folder else "File", "path": full_path, "size": size_kb})

                    s["recent_items"].insert(0, {"name": item.get("FileLeafRef"), "type": "Folder" if is_folder else "File", "path": full_path})
                    s["recent_items"] = s["recent_items"][:5]
            
            if not next_href or page_count > 100: # Limit to 500k items
                break

        tmp = tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False)
        tmp.close()
        df = pd.DataFrame(records)
        if not df.empty:
            df = df.sort_values(["Path", "Type"], ascending=[True, False]).reset_index(drop=True)
        
        with pd.ExcelWriter(tmp.name, engine="openpyxl") as writer:
            df.to_excel(writer, index=False, sheet_name="Metadata")
            writer.sheets["Metadata"].freeze_panes = "A2"
            
        _set(sid, status="done", records_count=len(records), output_file=tmp.name)
        _log(sid, "Success! File ready for download.")
        save_cache() # Save token updates
        
    except Exception as e:
        _log(sid, f"Fatal Error: {str(e)}", "error")
        _set(sid, status="error", error_msg=str(e))

# ─── Auth Logic ──────────────────────────────────────────────────────────────

def _auth_worker(sid):
    s = _get(sid)
    if not s: return
    try:
        # Check if we are waiting for device flow
        if s.get("flow"):
            res = s["msal_app"].acquire_token_by_device_flow(s["flow"])
            if "access_token" in res:
                _complete_auth(sid, res["access_token"])
            else:
                _set(sid, status="error", error_msg=res.get("error_description", "Auth failed."))
    except Exception as e:
        _set(sid, status="error", error_msg=str(e))

def _complete_auth(sid, token):
    headers = {"Authorization": f"Bearer {token}", "Accept": "application/json;odata=verbose"}
    _set(sid, status="authenticated", headers=headers)
    save_cache()
    s = _get(sid)
    if s and s.get("mode") == "extract":
        _run_stream_extraction(sid)

# ─── Routes ───────────────────────────────────────────────────────────────────

@app.route("/")
def index(): return render_template("index.html")

@app.route("/api/start", methods=["POST"])
def start():
    data = request.json
    url_raw = data.get("site_url", "").strip() # Fixed key name
    email = data.get("email", "").strip()
    p = urlparse(url_raw)
    base_url = f"{p.scheme}://{p.netloc}"
    scopes = [f"{base_url}/.default"]
    
    try:
        msal_app = msal.PublicClientApplication(MSAL_CLIENT_ID, authority=MSAL_AUTHORITY, token_cache=token_cache)
        
        # 1. Try Silent Auth
        accounts = msal_app.get_accounts(username=email)
        if accounts:
            result = msal_app.acquire_token_silent(scopes, account=accounts[0])
            if result and "access_token" in result:
                sid = str(uuid.uuid4())
                mode = data.get("mode", "extract")
                with _lock:
                    _sessions[sid] = {
                        "id": sid, "base_url": base_url, "site_path": p.path.rstrip("/"),
                        "root_folder": data.get("root_folder", "Documents"),
                        "status": "authenticated", "log": [], "records_count": 0, "headers": None,
                        "mode": mode, "total_size_bytes": 0, "type_counts": {},
                        "file_count": 0, "folder_count": 0, "recent_items": [], "folder_sizes": {}, "large_files": [],
                        "explorer_sample": []
                    }
                # If discovery mode, don't start extraction
                if mode == "extract":
                    threading.Thread(target=_complete_auth, args=(sid, result["access_token"]), daemon=True).start()
                else:
                    _complete_auth(sid, result["access_token"])
                return jsonify({"sid": sid, "status": "authenticated"}) # Fixed key name

        # 2. Start Device Flow if silent fails
        flow = msal_app.initiate_device_flow(scopes=scopes)
        if "user_code" not in flow: return jsonify({"error": flow.get("error_description", "Auth Error")}), 500

        sid = str(uuid.uuid4())
        mode = data.get("mode", "extract")
        with _lock:
            _sessions[sid] = {
                "id": sid, "base_url": base_url, "site_path": p.path.rstrip("/"),
                "root_folder": data.get("root_folder", "Documents"),
                "status": "pending_auth", "log": [], "records_count": 0,
                "msal_app": msal_app, "flow": flow, "user_code": flow["user_code"],
                "mode": mode, "total_size_bytes": 0, "type_counts": {},
                "file_count": 0, "folder_count": 0, "recent_items": [], "folder_sizes": {}, "large_files": [],
                "explorer_sample": []
            }
        threading.Thread(target=_auth_worker, args=(sid,), daemon=True).start()
        return jsonify({"sid": sid, "status": "pending_auth", "user_code": flow["user_code"], "auth_url": flow["verification_uri"]}) # Fixed keys
    except Exception as e:
        return jsonify({"error": str(e)}), 500

@app.route("/api/discover_libs", methods=["POST"])
def discover_libs_direct():
    data = request.json
    url_raw = data.get("site_url", "").strip()
    email = data.get("email", "").strip()
    p = urlparse(url_raw)
    base_url = f"{p.scheme}://{p.netloc}"
    site_path = p.path.rstrip("/")
    
    try:
        msal_app = msal.PublicClientApplication(MSAL_CLIENT_ID, authority=MSAL_AUTHORITY, token_cache=token_cache)
        accounts = msal_app.get_accounts(username=email)
        if not accounts: return jsonify({"error": "Please click Start Extraction first to log in."}), 401
        
        result = msal_app.acquire_token_silent([f"{base_url}/.default"], account=accounts[0])
        if not result: return jsonify({"error": "Auth session expired"}), 401
        
        headers = {"Authorization": f"Bearer {result['access_token']}", "Accept": "application/json;odata=verbose"}
        resp = requests.get(f"{base_url}{site_path}/_api/web/lists?$filter=BaseTemplate eq 101", headers=headers, timeout=20)
        resp.raise_for_status()
        libs = [l["Title"] for l in resp.json()["d"]["results"]]
        return jsonify(libs)
    except Exception as e:
        return jsonify({"error": str(e)}), 500

@app.route("/api/status/<sid>")
def status(sid):
    s = _get(sid)
    if not s: return jsonify({"error": "Not found"}), 404
    return jsonify({
        "status": s["status"], 
        "records_count": s["records_count"], 
        "log": s["log"][-20:], 
        "error_msg": s.get("error_msg"), 
        "user_code": s.get("user_code"),
        "total_size_bytes": s.get("total_size_bytes", 0),
        "type_counts": s.get("type_counts", {}),
        "file_count": s.get("file_count", 0),
        "folder_count": s.get("folder_count", 0),
        "recent_items": s.get("recent_items", []),
        "large_files_count": len(s.get("large_files", [])),
        "top_folders": sorted(s.get("folder_sizes", {}).items(), key=lambda x: x[1], reverse=True)[:5],
        "explorer_sample": s.get("explorer_sample", []),
        "zip_ready": s.get("zip_ready"),
        "zip_path": s.get("zip_path"),
        "zip_progress": s.get("zip_progress", 0),
        "zip_total": s.get("zip_total", 0)
    })

@app.route("/api/discover/<sid>")
def discover(sid):
    s = _get(sid)
    if not s or not s.get("headers"): return jsonify({"error": "Not authenticated"}), 401
    
    try:
        site_url = f"{s['base_url']}{s['site_path']}"
        url = f"{site_url}/_api/web/lists?$filter=BaseTemplate eq 101&$select=Title"
        resp = requests.get(url, headers=s["headers"], timeout=30)
        resp.raise_for_status()
        libs = [l["Title"] for l in resp.json()["d"]["results"]]
        return jsonify({"libraries": libs})
    except Exception as e:
        return jsonify({"error": str(e)}), 500

@app.route("/api/run/<sid>", methods=["POST"])
def run_extraction(sid):
    data = request.json
    s = _get(sid)
    if not s: return jsonify({"error": "Session not found"}), 404
    
    _set(sid, root_folder=data.get("root_folder", "Documents"), mode="extract")
    threading.Thread(target=_run_stream_extraction, args=(sid,), daemon=True).start()
    return jsonify({"status": "started"})

@app.route("/api/download/<sid>")
def download(sid):
    s = _get(sid)
    if not s or not s.get("output_file"): return "File not ready", 404
    return send_file(s["output_file"], as_attachment=True, download_name="SharePoint_Metadata.xlsx")

@app.route("/api/file/download")
def download_file():
    sid = request.args.get("sid")
    path = request.args.get("path")
    s = _get(sid)
    
    if not s:
        return "Session expired or server restarted. Please refresh the page and try again.", 401
    if not s.get("headers"):
        return "Not authenticated. Please log in first.", 401
    
    try:
        site_url = f"{s['base_url']}{s['site_path']}"
        file_url = f"{site_url}/_api/web/GetFileByServerRelativeUrl('{quote(path)}')/$value"
        resp = requests.get(file_url, headers=s["headers"], stream=True, timeout=60)
        
        if not resp.ok:
            error_text = resp.text
            try:
                # Try to extract a clean error from SharePoint JSON
                error_text = resp.json().get("error", {}).get("message", {}).get("value", error_text)
            except: pass
            return f"SharePoint Error: {error_text}", resp.status_code

        filename = path.split("/")[-1]
        return send_file(
            resp.raw,
            as_attachment=True,
            download_name=filename,
            mimetype=resp.headers.get("Content-Type")
        )
    except Exception as e:
        return f"Download Failed: {str(e)}", 500

@app.route("/api/folder/download")
def download_folder_disabled():
    return "This feature has been replaced by the direct SharePoint link for better performance.", 403

if __name__ == "__main__":
    app.run(debug=True, host="0.0.0.0", port=5000, threaded=True, use_reloader=False)
