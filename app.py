from flask import Flask, request, jsonify, render_template, stream_with_context, Response, redirect, session
import requests
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from datetime import datetime, timedelta
import io
import json
import os
import base64
import secrets
import time
from threading import Lock


app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "acc-extractor-secret-key-2024-xK9mP3qR")
app.permanent_session_lifetime = timedelta(days=30)

APS_BASE = "https://developer.api.autodesk.com"
OAUTH_CALLBACK = os.environ.get("OAUTH_CALLBACK", "http://localhost:5000/callback")

OAUTH_SCOPES = "data:read account:read"

# Client credentials are supplied per-request by the user via the login form
# (see /login route below). They are never stored server-side.

# ── BOOKMARKLET RELAY STORAGE ────────────────────────────────────────────────
TOKEN_STORE = {}              # {pair_code: {"token": str, "updated_at": float}}
TOKEN_STORE_LOCK = Lock()
TOKEN_TTL = 3600              # 1 hour, matches ACC token lifetime
ALLOWED_BOOKMARKLET_ORIGINS = {
    "https://acc.autodesk.com",
    "https://docs.b360.autodesk.com",
}

@app.before_request
def _make_session_permanent():
    session.permanent = True

# ── HELPERS ──────────────────────────────────────────────────────────────────

def get_token_2legged(client_id, client_secret):
    r = requests.post(f"{APS_BASE}/authentication/v2/token", data={
        "client_id": client_id,
        "client_secret": client_secret,
        "grant_type": "client_credentials",
        "scope": "data:read account:read"
    })
    data = r.json()
    return data.get("access_token"), data.get("error_description")

def api_get(token, url):
    try:
        r = requests.get(url, headers={"Authorization": f"Bearer {token}"}, timeout=30)
        return r.json()
    except:
        return {}

def get_folder_contents(token, project_id, folder_id):
    r = api_get(token, f"{APS_BASE}/data/v1/projects/{project_id}/folders/{folder_id}/contents")
    return r.get("data", []), r.get("included", [])

# ── EXCEL HELPERS ─────────────────────────────────────────────────────────────

def make_header(ws, headers, color="1F4E79"):
    for i, h in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=i, value=h)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor=color)
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.row_dimensions[1].height = 30

def set_widths(ws, widths):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

# ── FILE SHEET ────────────────────────────────────────────────────────────────

FILE_HEADERS = ["#","File Name","Description","Source File Name","Item ID","File Type",
                "Size (Bytes)","Size (KB)","Size (MB)","Version No","Version ID",
                "Created By","Created By ID","Created Date",
                "Modified By","Modified By ID","Modified Date",
                "Process State","Extraction State","Review State",
                "Conforming Status","Splitting State","Hidden","Reserved",
                "Storage URN","Derivatives URN","Thumbnails URN",
                "Web View URL","Folder Path"]

FILE_WIDTHS = [4,40,40,40,45,10,14,10,10,10,45,18,18,25,18,18,25,20,18,18,18,16,8,8,50,50,50,70,40]

def write_files_to_sheet(ws, files, color="1F4E79"):
    make_header(ws, FILE_HEADERS, color)
    for idx, f in enumerate(files, start=1):
        r = idx + 1
        vals = [idx, f.get("file_name",""), f.get("description",""), f.get("source_file_name",""), f.get("item_id",""),
                f.get("file_type",""), f.get("size_bytes",0), f.get("size_kb",0), f.get("size_mb",0),
                f.get("version_number",""), f.get("version_id",""),
                f.get("created_by",""), f.get("created_by_id",""), f.get("created_date",""),
                f.get("modified_by",""), f.get("modified_by_id",""), f.get("modified_date",""),
                f.get("process_state",""), f.get("extraction_state",""), f.get("review_state",""),
                f.get("conforming_status",""), f.get("splitting_state",""),
                f.get("hidden",""), f.get("reserved",""),
                f.get("storage_urn",""), f.get("derivatives_urn",""), f.get("thumbnails_urn",""),
                f.get("web_view",""), f.get("folder_path","")]
        for c, v in enumerate(vals, start=1):
            ws.cell(row=r, column=c, value=str(v) if v else "")
    set_widths(ws, FILE_WIDTHS)

# ── ISSUES SHEET ──────────────────────────────────────────────────────────────

ISSUE_HEADERS = ["#","Issue ID","Display ID","Title","Description","Status",
                 "Assigned To","Due Date","Start Date","Location","Location Details",
                 "Linked File","Linked File Type","Created By","Created At",
                 "Updated At","Comment Count","Attachment Count","Has Markups","Published"]

ISSUE_WIDTHS = [4,38,10,40,50,15,20,15,15,20,25,50,18,18,22,22,12,12,12,10]

def write_issues_to_sheet(ws, issues, color="7B2C2C"):
    make_header(ws, ISSUE_HEADERS, color)
    for idx, issue in enumerate(issues, start=1):
        r = idx + 1
        linked_file = ""
        linked_type = ""
        docs = issue.get("linkedDocuments", [])
        if docs:
            details = docs[0].get("details", {})
            viewable = details.get("viewable", {})
            linked_file = viewable.get("name", "")
            linked_type = docs[0].get("type", "")
        elif issue.get("placements"):
            p = issue["placements"][0]
            linked_file = p.get("viewable", {}).get("name", "")
            linked_type = p.get("type", "")

        vals = [
            idx,
            issue.get("id", ""),
            issue.get("displayId", ""),
            issue.get("title", ""),
            issue.get("description", "") or "",
            issue.get("status", ""),
            issue.get("assignedTo", "") or "",
            issue.get("dueDate", "") or "",
            issue.get("startDate", "") or "",
            issue.get("locationId", "") or "",
            issue.get("locationDetails", "") or "",
            linked_file,
            linked_type,
            issue.get("createdBy", "") or "",
            issue.get("createdAt", "") or "",
            issue.get("updatedAt", "") or "",
            issue.get("commentCount", 0),
            issue.get("attachmentCount", 0),
            "Yes" if issue.get("snapshotHasMarkups") else "No",
            "Yes" if issue.get("published") else "No",
        ]
        for c, v in enumerate(vals, start=1):
            ws.cell(row=r, column=c, value=str(v) if v is not None else "")
    set_widths(ws, ISSUE_WIDTHS)

# ── MARKUPS SHEET ─────────────────────────────────────────────────────────────

MARKUP_HEADERS = ["#","Markup UID","Type","Content/Text","Status","Published",
                  "Created By (OxygenID)","Created At","Updated At",
                  "File Name","File URN","Page Name","Page Number",
                  "Layer UID","Viewable GUID","Transform X","Transform Y",
                  "Width","Height","Stroke Color","Fill Color","Font Size","Deleted"]

MARKUP_WIDTHS = [4,38,20,50,12,10,20,22,22,40,60,15,12,38,38,12,12,10,10,18,18,10,8]

def write_markups_to_sheet(ws, markups, color="1A5276"):
    make_header(ws, MARKUP_HEADERS, color)
    for idx, m in enumerate(markups, start=1):
        r = idx + 1
        meta     = m.get("meta", {})
        placement = m.get("placement", {})
        layer    = placement.get("layerInfo", {}) if placement else {}
        viewable = placement.get("viewableInfo", {}) if placement else {}
        transform = placement.get("transform", []) if placement else []

        # Stroke color RGB
        stroke = meta.get("stroke", {})
        stroke_str = f"rgb({stroke.get('r',0)},{stroke.get('g',0)},{stroke.get('b',0)})" if stroke else ""

        # Fill color RGB
        fill = meta.get("fill", {})
        fill_str = f"rgba({fill.get('r',0)},{fill.get('g',0)},{fill.get('b',0)},{fill.get('a',0)})" if fill else ""

        vals = [
            idx,
            m.get("uid", ""),
            m.get("type", ""),
            meta.get("content", "") or "",
            "deleted" if m.get("deleted") else "active",
            "Yes" if placement.get("published") else "No",
            m.get("createdByOxygenId", "") or "",
            m.get("createdAt", "") or "",
            m.get("updatedAt", "") or "",
            layer.get("baseEntityUrn", "").split("?")[0].split(":")[-1] if layer.get("baseEntityUrn") else "",
            layer.get("baseEntityUrn", "") or "",
            viewable.get("viewableName", "") or "",
            viewable.get("viewableId", "") or "",
            layer.get("layerUid", "") or "",
            viewable.get("viewableGuid", "") or "",
            str(transform[4]) if len(transform) > 4 else "",
            str(transform[5]) if len(transform) > 5 else "",
            str(meta.get("width", "") or ""),
            str(meta.get("height", "") or ""),
            stroke_str,
            fill_str,
            str(meta.get("fontSize", "") or ""),
            "Yes" if m.get("deleted") else "No",
        ]
        for c, v in enumerate(vals, start=1):
            ws.cell(row=r, column=c, value=str(v) if v is not None else "")
    set_widths(ws, MARKUP_WIDTHS)

# ── FETCH FUNCTIONS ───────────────────────────────────────────────────────────

def fetch_issues(token, project_id):
    """Fetch all issues from ACC project using 3-legged token"""
    all_issues = []
    offset = 0
    limit = 100
    clean_project_id = project_id.lstrip("b.")
    while True:
        url = (f"{APS_BASE}/construction/issues/v1/projects/{clean_project_id}/issues"
               f"?limit={limit}&offset={offset}")
        r = requests.get(url, headers={"Authorization": f"Bearer {token}"}, timeout=30)
        if r.status_code != 200:
            break
        data = r.json()
        results = data.get("results", [])
        all_issues.extend(results)
        pagination = data.get("pagination", {})
        total = pagination.get("totalResults", 0)
        offset += limit
        if offset >= total or not results:
            break
    return all_issues

def markup_headers(token):
    """Standard headers for markups API"""
    return {
        "Authorization": f"Bearer {token}",
        "Region": "US",
        "x-requested-by": "ktor-scribble-client",
        "Accept": "application/json"
    }

def fetch_markups_for_entity(token, project_id, base_entity_uid):
    """Fetch markups for a single base_entity_uid"""
    clean_project_id = project_id.lstrip("b.")
    url = (f"{APS_BASE}/construction/markups/v2/projects/{clean_project_id}"
           f"/base-entity/{base_entity_uid}/annotations2?limit=500")
    try:
        r = requests.get(url, headers=markup_headers(token), timeout=30)
        if r.status_code == 200:
            return r.json().get("data", [])
    except Exception:
        pass
    return []

def get_base_entity_uids_via_batch(token, project_id, all_files):
    """
    CONFIRMED WORKING approach:
    POST /dm/v3/projects/{pid}/documents:batch-get
    Body: {"urns": [lineage_urn1, lineage_urn2, ...]}
    Response: results[].includedVersion.id = baseEntityUid ✅
    """
    clean_pid = project_id.lstrip("b.")
    
    # item_id = "urn:adsk.wipprod:dm.lineage:XXXX" — yeh lineage URN hai
    # Batch mein max 50 bhejo
    uid_map = {}  # {baseEntityUid: file_info}
    file_by_version_urn = {f.get("version_id", ""): f for f in all_files}
    
    # Files ko batches mein process karo
    batch_size = 50
    files_with_lineage = [f for f in all_files if f.get("item_id", "").startswith("urn:adsk")]
    
    for i in range(0, len(files_with_lineage), batch_size):
        batch = files_with_lineage[i:i+batch_size]
        lineage_urns = [f["item_id"] for f in batch]
        
        try:
            url = f"https://developer.api.autodesk.com/dm/v3/projects/{clean_pid}/documents:batch-get"
            print(f"[MARKUPS] batch-get URL: {url}")
            print(f"[MARKUPS] URNs: {lineage_urns}")
            r = requests.post(url, 
                headers={
                    "Authorization": f"Bearer {token[:20]}...",
                    "Content-Type": "application/json",
                    "Region": "US",
                    "x-requested-by": "ktor-scribble-client"
                },
                json={"urns": lineage_urns},
                timeout=30
            )
            print(f"[MARKUPS] batch-get status: {r.status_code}")
            print(f"[MARKUPS] batch-get response: {r.text[:300]}")
            r2 = requests.post(url,
                headers={
                    "Authorization": f"Bearer {token}",
                    "Content-Type": "application/json",
                    "Region": "US",
                    "x-requested-by": "ktor-scribble-client"
                },
                json={"urns": lineage_urns},
                timeout=30
            )
            if r2.status_code == 200:
                data = r2.json()
                for result in data.get("results", []):
                    included = result.get("includedVersion", {})
                    base_uid = included.get("id", "")
                    version_urn = included.get("urn", "")
                    if base_uid:
                        fi = file_by_version_urn.get(version_urn, {})
                        uid_map[base_uid] = fi
                        print(f"[MARKUPS] Got UID: {base_uid}")
        except Exception as e:
            print(f"[MARKUPS] batch-get exception: {e}")
    
    return uid_map


def fetch_all_markups(token, project_id, all_files):
    """
    CONFIRMED WORKING pipeline:
    1. POST /dm/v3/projects/{pid}/documents:batch-get → baseEntityUid per file
    2. GET /construction/markups/v2/projects/{pid}/base-entity/{uid}/annotations2
    """
    all_markups = []
    clean_pid = project_id.lstrip("b.")
    hdrs = markup_headers(token)
    file_by_urn = {f.get("version_id", ""): f for f in all_files}

    # Step 1: Get baseEntityUid for each file via batch-get
    uid_map = get_base_entity_uids_via_batch(token, clean_pid, all_files)

    # Step 2: Fetch annotations2 for each uid
    for uid, file_info in uid_map.items():
        try:
            url = (f"{APS_BASE}/construction/markups/v2/projects/{clean_pid}"
                   f"/base-entity/{uid}/annotations2?limit=500")
            r = requests.get(url, headers=hdrs, timeout=30)
            if r.status_code == 200:
                for mk in r.json().get("data", []):
                    layer   = (mk.get("placement") or {}).get("layerInfo", {})
                    urn     = layer.get("baseEntityUrn", "")
                    matched = file_by_urn.get(urn) or file_info or {}
                    mk["_file_name"]   = matched.get("file_name", "")
                    mk["_folder_path"] = matched.get("folder_path", "")
                    all_markups.append(mk)
        except Exception:
            pass

    return all_markups


# Keep old name for backward compat
def fetch_markups_for_file(token, project_id, base_entity_uid):
    return fetch_markups_for_entity(token, project_id, base_entity_uid)

def _dummy_end():
    pass
_dummy_end_marker = True


# ── GENERATE EXCEL ────────────────────────────────────────────────────────────

def generate_excel(all_files, all_folders, folder_sheets, hub_name, project_name,
                   issues=None, markups=None):
    wb = openpyxl.Workbook()

    # Summary sheet
    ws_summary = wb.active
    ws_summary.title = "Summary"
    make_header(ws_summary, ["Field", "Value"], color="154360")
    total_size = sum(f.get("size_bytes", 0) for f in all_files)
    summary = [
        ("Hub", hub_name),
        ("Project", project_name),
        ("Total Files", len(all_files)),
        ("Total Folders", len(all_folders)),
        ("Total Issues", len(issues) if issues else 0),
        ("Total Markups", len(markups) if markups else 0),
        ("Total Size (KB)", round(total_size/1024, 2)),
        ("Total Size (MB)", round(total_size/1024/1024, 2)),
        ("Report Generated", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
    ]
    for i, (field, val) in enumerate(summary, start=2):
        ws_summary.cell(row=i, column=1, value=field).font = Font(bold=True)
        ws_summary.cell(row=i, column=2, value=str(val))
    set_widths(ws_summary, [25, 50])

    # Folders sheet
    ws_folders = wb.create_sheet("Folders")
    make_header(ws_folders, ["#","Folder Name","Folder ID","Folder Path",
                             "Total Files","Created By","Created Date",
                             "Modified By","Modified Date","Web View URL"], color="375623")
    for idx, fo in enumerate(all_folders, start=1):
        r = idx + 1
        vals = [idx, fo.get("folder_name",""), fo.get("folder_id",""), fo.get("folder_path",""),
                fo.get("total_files",""), fo.get("created_by",""), fo.get("created_date",""),
                fo.get("modified_by",""), fo.get("modified_date",""), fo.get("web_view","")]
        for c, v in enumerate(vals, start=1):
            ws_folders.cell(row=r, column=c, value=str(v) if v else "")
    set_widths(ws_folders, [4,25,45,50,12,18,25,18,25,70])

    # All Files sheet
    ws_all = wb.create_sheet("All Files")
    write_files_to_sheet(ws_all, all_files, color="1F4E79")

    # Per-folder sheets
    folder_colors = ["375623","7B2C2C","4A235A","154360","7E5109","1A5276","145A32","4A235A"]
    for i, (sheet_name, files) in enumerate(folder_sheets.items()):
        ws = wb.create_sheet(sheet_name[:31])
        color = folder_colors[i % len(folder_colors)]
        write_files_to_sheet(ws, files, color=color)

    # File Type Summary
    ws_type = wb.create_sheet("File Type Summary")
    make_header(ws_type, ["File Type","Count","Total Size (KB)","Total Size (MB)"], color="4A235A")
    type_data = {}
    for f in all_files:
        ft = f.get("file_type") or "unknown"
        if ft not in type_data:
            type_data[ft] = {"count": 0, "size": 0}
        type_data[ft]["count"] += 1
        type_data[ft]["size"] += f.get("size_bytes", 0)
    for i, (ft, d) in enumerate(type_data.items(), start=2):
        ws_type.cell(row=i, column=1, value=ft)
        ws_type.cell(row=i, column=2, value=d["count"])
        ws_type.cell(row=i, column=3, value=round(d["size"]/1024, 2))
        ws_type.cell(row=i, column=4, value=round(d["size"]/1024/1024, 4))
    set_widths(ws_type, [15,10,18,15])

    # Issues sheet
    if issues:
        ws_issues = wb.create_sheet("Issues")
        write_issues_to_sheet(ws_issues, issues, color="7B2C2C")

    # Markups sheet
    if markups:
        ws_markups = wb.create_sheet("Markups")
        write_markups_to_sheet(ws_markups, markups, color="1A5276")

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output

# ── STREAM EXCEL ──────────────────────────────────────────────────────────────

def stream_excel(excel, filename):
    excel_bytes = excel.read()
    excel_b64 = base64.b64encode(excel_bytes).decode('ascii')
    chunk_size = 512 * 1024
    total_chunks = (len(excel_b64) + chunk_size - 1) // chunk_size
    yield f"data: {json.dumps({'status': 'start', 'total_chunks': total_chunks, 'filename': filename})}\n\n"
    for i in range(total_chunks):
        chunk = excel_b64[i*chunk_size:(i+1)*chunk_size]
        yield f"data: {json.dumps({'status': 'chunk', 'index': i, 'data': chunk})}\n\n"
    yield f"data: {json.dumps({'status': 'done'})}\n\n"

# ── FETCH FILES RECURSIVE ─────────────────────────────────────────────────────

def fetch_files_recursive(token, project_id, folder_id, folder_path):
    all_files = []
    items, included = get_folder_contents(token, project_id, folder_id)
    included_map = {v["id"]: v for v in included}

    for item in items:
        if item["type"] == "folders":
            attr = item["attributes"]
            if attr.get("hidden"):
                continue
            sub_name = attr.get("displayName", "")
            sub_path = folder_path + " → " + sub_name if folder_path else sub_name
            sub_files = fetch_files_recursive(token, project_id, item["id"], sub_path)
            all_files.extend(sub_files)

        elif item["type"] == "items":
            attr = item["attributes"]
            tip_id = item["relationships"]["tip"]["data"]["id"]
            ver = included_map.get(tip_id, {})
            va = ver.get("attributes", {})
            vr = ver.get("relationships", {})
            ext = va.get("extension", {}).get("data", {})
            size = va.get("storageSize", 0)
            item_id = item.get("id", "")

            description = attr.get("extension", {}).get("data", {}).get("description", "")
            if not description:
                custom_attrs = va.get("extension", {}).get("customAttributes", [])
                for ca in custom_attrs:
                    if ca.get("name") == "6602471":
                        description = ca.get("value", "")
                        break

            # base_entity_uid: item lineage ID (urn:adsk.wipprod:dm.lineage:XXXX → last part)
            # version_id format: urn:adsk.wipprod:fs.file:vf.XXXX?version=N
            # Markups API needs base_entity_uid which comes from item lineage
            lineage_uid = item_id.split(":")[-1] if ":" in item_id else item_id

            all_files.append({
                "file_name": attr.get("displayName", ""),
                "description": description,
                "source_file_name": ext.get("sourceFileName", ""),
                "item_id": item_id,
                "lineage_uid": lineage_uid,
                "file_type": va.get("fileType", ""),
                "size_bytes": size,
                "size_kb": round(size/1024, 2) if size else 0,
                "size_mb": round(size/1024/1024, 4) if size else 0,
                "version_number": va.get("versionNumber", ""),
                "version_id": ver.get("id", ""),
                "created_by": attr.get("createUserName", ""),
                "created_by_id": attr.get("createUserId", ""),
                "created_date": attr.get("createTime", ""),
                "modified_by": attr.get("lastModifiedUserName", ""),
                "modified_by_id": attr.get("lastModifiedUserId", ""),
                "modified_date": attr.get("lastModifiedTime", ""),
                "process_state": ext.get("processState", ""),
                "extraction_state": ext.get("extractionState", ""),
                "review_state": ext.get("reviewState", ""),
                "conforming_status": ext.get("conformingStatus", ""),
                "splitting_state": ext.get("splittingState", ""),
                "hidden": str(attr.get("hidden", "")),
                "reserved": str(attr.get("reserved", "")),
                "storage_urn": vr.get("storage", {}).get("data", {}).get("id", ""),
                "derivatives_urn": vr.get("derivatives", {}).get("data", {}).get("id", ""),
                "thumbnails_urn": vr.get("thumbnails", {}).get("data", {}).get("id", ""),
                "web_view": item.get("links", {}).get("webView", {}).get("href", ""),
                "folder_path": folder_path
            })
    return all_files

# ── ROUTES ────────────────────────────────────────────────────────────────────

@app.route("/")
def index():
    return render_template("index.html")

@app.route("/projects")
def projects_page():
    return render_template("index.html")

# Catch-all for React Router refresh support (/explorer, etc.)
# Added for SPA — does NOT change any existing API behavior.
@app.route("/explorer")
def explorer_page():
    return render_template("index.html")

# ── BOOKMARKLET TOKEN RELAY ROUTES ───────────────────────────────────────────

@app.route("/token-helper")
def token_helper():
    """Renders the install page; injects this session's pair_code into the bookmarklet."""
    pair_code = session.get("pair_code")
    if not pair_code:
        pair_code = secrets.token_urlsafe(16)
        session["pair_code"] = pair_code
        session.modified = True
    return render_template("install-bookmarklet.html", pair_code=pair_code)


@app.route("/api/token-push", methods=["POST", "OPTIONS"])
def push_token():
    """Bookmarklet (running on acc.autodesk.com) POSTs captured tokens here."""
    origin = request.headers.get("Origin", "")
    cors_origin = origin if origin in ALLOWED_BOOKMARKLET_ORIGINS else "https://acc.autodesk.com"

    if request.method == "OPTIONS":
        resp = jsonify({})
        resp.headers["Access-Control-Allow-Origin"]  = cors_origin
        resp.headers["Access-Control-Allow-Methods"] = "POST, OPTIONS"
        resp.headers["Access-Control-Allow-Headers"] = "Content-Type"
        resp.headers["Access-Control-Max-Age"]       = "86400"
        return resp

    data      = request.get_json(silent=True) or {}
    pair_code = (data.get("pair_code") or "").strip()
    token     = (data.get("token") or "").strip()

    if not pair_code or not token or len(token) < 20:
        resp = jsonify({"ok": False, "error": "Missing pair_code or token"})
        resp.headers["Access-Control-Allow-Origin"] = cors_origin
        return resp, 400

    now = time.time()
    with TOKEN_STORE_LOCK:
        TOKEN_STORE[pair_code] = {"token": token, "updated_at": now}
        expired = [k for k, v in TOKEN_STORE.items() if now - v["updated_at"] > TOKEN_TTL]
        for k in expired:
            del TOKEN_STORE[k]

    resp = jsonify({"ok": True})
    resp.headers["Access-Control-Allow-Origin"] = cors_origin
    return resp


@app.route("/api/token-pull")
def pull_token():
    """Extractor frontend polls this to get the latest synced token for this session."""
    pair_code = session.get("pair_code")
    if not pair_code:
        return jsonify({"status": "not_paired", "token": None})

    with TOKEN_STORE_LOCK:
        entry = TOKEN_STORE.get(pair_code)

    if not entry:
        return jsonify({"status": "no_token_yet", "token": None, "pair_code": pair_code})

    age = int(time.time() - entry["updated_at"])
    if age > TOKEN_TTL:
        with TOKEN_STORE_LOCK:
            TOKEN_STORE.pop(pair_code, None)
        return jsonify({"status": "expired", "token": None})

    return jsonify({
        "status": "ok",
        "token": entry["token"],
        "age_seconds": age,
    })


@app.route("/api/token-clear", methods=["POST"])
def clear_token():
    """Clears the stored token for this session (called on logout)."""
    pair_code = session.get("pair_code")
    if pair_code:
        with TOKEN_STORE_LOCK:
            TOKEN_STORE.pop(pair_code, None)
    return jsonify({"ok": True})

# ── EXISTING ROUTES CONTINUE ─────────────────────────────────────────────────

@app.route("/auth/autodesk")
def auth_autodesk():
    client_id = request.args.get("client_id", "")
    client_secret = request.args.get("client_secret", "")
    if not client_id or not client_secret:
        return redirect("/?error=missing_credentials")
    session["oauth_client_id"] = client_id
    session["oauth_client_secret"] = client_secret
    session.modified = True
    state_data = base64.b64encode(f"{client_id}|||{client_secret}".encode()).decode()
    auth_url = (
        f"{APS_BASE}/authentication/v2/authorize"
        f"?response_type=code"
        f"&client_id={client_id}"
        f"&redirect_uri={OAUTH_CALLBACK}"
        f"&scope={OAUTH_SCOPES.replace(' ', '%20')}"
        f"&state={state_data}"
    )
    return redirect(auth_url)

@app.route("/callback")
def callback():
    code = request.args.get("code")
    state = request.args.get("state", "")
    if not code:
        return redirect("/?error=no_code")

    client_id = None
    client_secret = None
    if state:
        try:
            decoded = base64.b64decode(state.encode()).decode()
            parts = decoded.split("|||")
            if len(parts) == 2:
                client_id, client_secret = parts[0], parts[1]
        except Exception:
            pass

    if not client_id or not client_secret:
        client_id = session.get("oauth_client_id")
        client_secret = session.get("oauth_client_secret")

    if not client_id or not client_secret:
        return redirect("/?error=missing_credentials")

    r = requests.post(f"{APS_BASE}/authentication/v2/token", data={
        "client_id": client_id,
        "client_secret": client_secret,
        "grant_type": "authorization_code",
        "code": code,
        "redirect_uri": OAUTH_CALLBACK
    })
    data = r.json()
    token = data.get("access_token")
    if not token:
        err = data.get("error_description", "token_failed")
        return redirect(f"/?error={err}")
    session["token_3legged"] = token
    session.modified = True
    return redirect("/projects")

@app.route("/api/projects")
def get_projects_oauth():
    token = session.get("token_3legged")
    if not token:
        return jsonify({"error": "Not authenticated"}), 401
    hubs = api_get(token, f"{APS_BASE}/project/v1/hubs").get("data", [])
    projects_list = []
    for hub in hubs:
        hub_id = hub["id"]
        hub_name = hub["attributes"]["name"]
        projects = api_get(token, f"{APS_BASE}/project/v1/hubs/{hub_id}/projects").get("data", [])
        for p in projects:
            projects_list.append({
                "hub_id": hub_id,
                "hub_name": hub_name,
                "project_id": p["id"],
                "project_name": p["attributes"]["name"]
            })
    return jsonify({"token": token, "projects": projects_list})

@app.route("/login", methods=["POST"])
def login():
    data = request.get_json(silent=True) or {}
    client_id     = (data.get("client_id") or "").strip()
    client_secret = (data.get("client_secret") or "").strip()
    if not client_id or not client_secret:
        return jsonify({"error": "Client ID and Client Secret are required"}), 400

    token, err = get_token_2legged(client_id, client_secret)
    if not token:
        return jsonify({"error": f"Login failed: {err}"}), 401
    hubs = api_get(token, f"{APS_BASE}/project/v1/hubs").get("data", [])
    projects_list = []
    for hub in hubs:
        hub_id = hub["id"]
        hub_name = hub["attributes"]["name"]
        projects = api_get(token, f"{APS_BASE}/project/v1/hubs/{hub_id}/projects").get("data", [])
        for p in projects:
            projects_list.append({
                "hub_id": hub_id,
                "hub_name": hub_name,
                "project_id": p["id"],
                "project_name": p["attributes"]["name"]
            })
    return jsonify({"token": token, "projects": projects_list})

@app.route("/api/folders", methods=["POST"])
def get_folders():
    data = request.json
    token = data.get("token")
    hub_id = data.get("hub_id")
    project_id = data.get("project_id")
    top_folders = api_get(token, f"{APS_BASE}/project/v1/hubs/{hub_id}/projects/{project_id}/topFolders").get("data", [])
    folders = []
    for folder in top_folders:
        fa = folder["attributes"]
        if fa.get("hidden"):
            continue
        folders.append({
            "id": folder["id"],
            "name": fa.get("displayName", ""),
            "objectCount": fa.get("objectCount", 0)
        })
    return jsonify({"folders": folders})

@app.route("/api/folders/children", methods=["POST"])
def get_folder_children():
    data = request.json
    token = data.get("token")
    project_id = data.get("project_id")
    folder_id = data.get("folder_id")
    items, _ = get_folder_contents(token, project_id, folder_id)
    children = []
    for item in items:
        if item["type"] == "folders":
            attr = item["attributes"]
            if attr.get("hidden"):
                continue
            children.append({
                "id": item["id"],
                "name": attr.get("displayName", ""),
                "objectCount": attr.get("objectCount", 0)
            })
    return jsonify({"children": children})

@app.route("/api/subfolders", methods=["POST"])
def get_subfolders():
    data = request.json
    token = data.get("token")
    project_id = data.get("project_id")
    folder_id = data.get("folder_id")
    items, _ = get_folder_contents(token, project_id, folder_id)
    folders = []
    for item in items:
        if item["type"] == "folders":
            attr = item["attributes"]
            if attr.get("hidden"):
                continue
            folders.append({
                "id": item["id"],
                "name": attr.get("displayName", ""),
                "objectCount": attr.get("objectCount", 0)
            })
    return jsonify({"folders": folders})

@app.route("/api/files", methods=["POST"])
def get_files():
    data = request.json
    token = data.get("token")
    project_id = data.get("project_id")
    folder_id = data.get("folder_id")
    folder_path = data.get("folder_path", "")
    files = fetch_files_recursive(token, project_id, folder_id, folder_path)
    return jsonify({"files": files})

@app.route("/api/issues", methods=["POST"])
def get_issues():
    data = request.json
    token = data.get("token") or session.get("token_3legged")
    project_id = data.get("project_id", "")
    if not token:
        return jsonify({"error": "3-legged token required for issues", "need_auth": True}), 401
    issues = fetch_issues(token, project_id)
    return jsonify({"issues": issues, "total": len(issues)})

@app.route("/api/markups", methods=["POST"])
def get_markups():
    """Markups fetch karo — 3-legged token + browser token dono try karo"""
    data = request.json
    token = data.get("token") or session.get("token_3legged")
    project_id = data.get("project_id", "")
    base_entity_uid = data.get("base_entity_uid", "")
    if not token:
        return jsonify({"error": "Token required", "need_auth": True}), 401
    markups = fetch_markups_for_file(token, project_id, base_entity_uid)
    return jsonify({"markups": markups, "total": len(markups)})


@app.route("/api/debug/markups", methods=["POST"])
def debug_markups():
    """Debug endpoint — exact status batao markups fetch ka"""
    data = request.json
    token = data.get("token", "").strip()
    project_id = data.get("project_id", "").strip()
    clean_project_id = project_id.lstrip("b.")
    
    results = {}
    
    hdrs = {
        "Authorization": f"Bearer {token}",
        "Region": "US",
        "x-requested-by": "ktor-scribble-client",
        "Accept": "application/json"
    }
    
    # Test 1: /layers
    try:
        r = requests.get(f"{APS_BASE}/construction/markups/v2/projects/{clean_project_id}/layers?limit=10", headers=hdrs, timeout=15)
        results["layers_status"] = r.status_code
        results["layers_body"]   = r.text[:300]
    except Exception as e:
        results["layers_error"] = str(e)

    # Test 2: /entities
    try:
        r = requests.get(f"{APS_BASE}/construction/markups/v2/projects/{clean_project_id}/entities?limit=10", headers=hdrs, timeout=15)
        results["entities_status"] = r.status_code
        results["entities_body"]   = r.text[:300]
    except Exception as e:
        results["entities_error"] = str(e)

    # Test 3: Project-level annotations2
    try:
        r = requests.get(f"{APS_BASE}/construction/markups/v2/projects/{clean_project_id}/annotations2?limit=10", headers=hdrs, timeout=15)
        results["proj_annotations_status"] = r.status_code
        results["proj_annotations_body"]   = r.text[:500]
    except Exception as e:
        results["proj_annotations_error"] = str(e)

    # Test 4: Known base_entity_uid direct call
    base_entity_uid = data.get("base_entity_uid", "412d367e-b0d8-4505-971b-82bbfb5c5394")
    try:
        url = f"{APS_BASE}/construction/markups/v2/projects/{clean_project_id}/base-entity/{base_entity_uid}/annotations2?limit=500"
        r = requests.get(url, headers=hdrs, timeout=15)
        results["known_uid_status"] = r.status_code
        results["known_uid_body"]   = r.text[:500]
    except Exception as e:
        results["known_uid_error"] = str(e)

    # Test 5: /files endpoint
    try:
        r = requests.get(f"{APS_BASE}/construction/markups/v2/projects/{clean_project_id}/files?limit=10", headers=hdrs, timeout=15)
        results["files_status"] = r.status_code
        results["files_body"]   = r.text[:500]
    except Exception as e:
        results["files_error"] = str(e)

    # Test 6: Token validity
    try:
        r = requests.get(f"{APS_BASE}/userprofile/v1/users/@me", headers={"Authorization": f"Bearer {token}"}, timeout=10)
        results["token_status"] = r.status_code
        if r.status_code == 200:
            u = r.json()
            results["token_user"] = u.get("userName") or u.get("email") or "valid"
        else:
            results["token_user"] = r.text[:100]
    except Exception as e:
        results["token_error"] = str(e)
    
    return jsonify(results)


@app.route("/extract-folder-selected", methods=["POST"])
def extract_folder_selected():
    """Selected files ke liye Issues + Markups ke saath Excel"""
    data = request.json
    hub_name        = data.get("hub_name", "")
    project_name    = data.get("project_name", "")
    folder_name     = data.get("folder_name", "")
    files           = data.get("files", [])
    project_id      = data.get("project_id", "")
    include_issues  = data.get("include_issues", False)
    include_markups = data.get("include_markups", False)

    def generate():
        try:
            three_token   = data.get("token_3legged") or session.get("token_3legged")
            browser_token = data.get("token_browser", "").strip()
            yield "data: " + json.dumps({"status": "processing", "message": "Processing %d files..." % len(files)}) + "\n\n"

            issues = None
            if include_issues and three_token:
                yield "data: " + json.dumps({"status": "processing", "message": "Fetching issues..."}) + "\n\n"
                issues = fetch_issues(three_token, project_id)
                yield "data: " + json.dumps({"status": "processing", "message": "Found %d issues..." % len(issues)}) + "\n\n"

            markups = None
            markup_token = browser_token or three_token
            if include_markups and markup_token:
                yield "data: " + json.dumps({"status": "processing", "message": "Fetching markups..."}) + "\n\n"
                markups = fetch_all_markups(markup_token, project_id, files)
                yield "data: " + json.dumps({"status": "processing", "message": "Found %d markups. Building Excel..." % len(markups)}) + "\n\n"

            folder_sheets = {}
            for f in files:
                fp = f.get("folder_path", "") or folder_name
                sheet_name = fp.split("\u2192")[-1].strip()[:31] or folder_name[:31]
                if sheet_name not in folder_sheets:
                    folder_sheets[sheet_name] = []
                folder_sheets[sheet_name].append(f)

            all_folders = [{
                "folder_name": folder_name, "folder_id": "",
                "folder_path": folder_name, "total_files": len(files),
                "created_by": "", "created_date": "",
                "modified_by": "", "modified_date": "", "web_view": ""
            }]
            excel = generate_excel(files, all_folders, folder_sheets, hub_name, project_name,
                                   issues=issues, markups=markups)
            filename = ("%s_%s_Selected.xlsx" % (project_name, folder_name)).replace(" ", "_")
            yield from stream_excel(excel, filename)
        except Exception as e:
            yield "data: " + json.dumps({"status": "error", "message": str(e)}) + "\n\n"

    return Response(stream_with_context(generate()), mimetype="text/event-stream")



@app.route("/api/test/markups-check", methods=["POST"])
def test_markups_check():
    """Test what frontend is sending"""
    data = request.json
    return jsonify({
        "received_include_markups": data.get("include_markups"),
        "received_token_browser_length": len(data.get("token_browser", "")),
        "received_token_browser_preview": data.get("token_browser", "")[:20] + "..." if data.get("token_browser") else "EMPTY",
        "received_include_issues": data.get("include_issues"),
        "received_project_id": data.get("project_id"),
        "files_count": len(data.get("files", [])),
        "files_have_item_id": bool(data.get("files", [{}])[0].get("item_id")) if data.get("files") else False,
        "first_file_item_id": data.get("files", [{}])[0].get("item_id", "MISSING") if data.get("files") else "NO FILES"
    })

@app.route("/extract-files", methods=["POST"])
def extract_files():
    data = request.json
    hub_name = data.get("hub_name", "")
    project_name = data.get("project_name", "")
    folder_name = data.get("folder_name", "")
    files = data.get("files", [])
    issues = data.get("issues", None)
    markups = data.get("markups", None)

    def generate():
        try:
            folder_sheets = {}
            for f in files:
                fp = f.get("folder_path", "") or folder_name
                sheet_name = fp.split("→")[-1].strip()[:31] or folder_name[:31]
                if sheet_name not in folder_sheets:
                    folder_sheets[sheet_name] = []
                folder_sheets[sheet_name].append(f)
            all_folders = [{
                "folder_name": folder_name,
                "folder_id": "",
                "folder_path": folder_name,
                "total_files": len(files),
                "created_by": "", "created_date": "",
                "modified_by": "", "modified_date": "", "web_view": ""
            }]
            excel = generate_excel(files, all_folders, folder_sheets, hub_name, project_name,
                                   issues=issues, markups=markups)
            filename = f"{project_name}_{folder_name}_Data.xlsx".replace(" ", "_")
            yield from stream_excel(excel, filename)
        except Exception as e:
            yield f"data: {json.dumps({'status': 'error', 'message': str(e)})}\n\n"

    return Response(stream_with_context(generate()), mimetype='text/event-stream')

@app.route("/extract-folder", methods=["POST"])
def extract_folder():
    data = request.json
    token = data.get("token")
    project_id = data.get("project_id")
    folder_id = data.get("folder_id")
    folder_name = data.get("folder_name", "")
    hub_name = data.get("hub_name", "")
    project_name = data.get("project_name", "")
    include_issues = data.get("include_issues", False)
    include_markups = data.get("include_markups", False)

    def generate():
        try:
            yield f"data: {json.dumps({'status': 'processing', 'message': 'Scanning folders...'})}\n\n"
            files = fetch_files_recursive(token, project_id, folder_id, folder_name)
            yield f"data: {json.dumps({'status': 'processing', 'message': f'Found {len(files)} files...'})}\n\n"

            three_token = data.get("token_3legged") or session.get("token_3legged")
            browser_token = data.get("token_browser", "").strip()

            issues = None
            if include_issues and three_token:
                yield f"data: {json.dumps({'status': 'processing', 'message': 'Fetching issues...'})}\n\n"
                issues = fetch_issues(three_token, project_id)
                yield f"data: {json.dumps({'status': 'processing', 'message': f'Found {len(issues)} issues...'})}\n\n"

            markups = None
            markup_token = browser_token or three_token
            if include_markups and markup_token:
                yield f"data: {json.dumps({'status': 'processing', 'message': 'Fetching markups (per file)...'})}\n\n"
                markups = fetch_all_markups(markup_token, project_id, files)
                yield f"data: {json.dumps({'status': 'processing', 'message': f'Found {len(markups)} markups. Building Excel...'})}\n\n"

            folder_sheets = {}
            for f in files:
                fp = f.get("folder_path", "") or folder_name
                sheet_name = fp.split("→")[-1].strip()[:31] or folder_name[:31]
                if sheet_name not in folder_sheets:
                    folder_sheets[sheet_name] = []
                folder_sheets[sheet_name].append(f)
            all_folders = [{
                "folder_name": folder_name, "folder_id": folder_id,
                "folder_path": folder_name, "total_files": len(files),
                "created_by": "", "created_date": "",
                "modified_by": "", "modified_date": "", "web_view": ""
            }]
            excel = generate_excel(files, all_folders, folder_sheets, hub_name, project_name,
                                   issues=issues, markups=markups)
            filename = f"{project_name}_{folder_name}_Data.xlsx".replace(" ", "_")
            yield from stream_excel(excel, filename)
        except Exception as e:
            yield f"data: {json.dumps({'status': 'error', 'message': str(e)})}\n\n"

    return Response(stream_with_context(generate()), mimetype='text/event-stream')

@app.route("/extract", methods=["POST"])
def extract():
    data = request.json
    token = data.get("token", "").strip()
    hub_id = data.get("hub_id", "").strip()
    hub_name = data.get("hub_name", "").strip()
    project_id = data.get("project_id", "").strip()
    project_name = data.get("project_name", "").strip()
    include_issues = data.get("include_issues", False)
    include_markups = data.get("include_markups", False)

    if not all([token, hub_id, project_id]):
        return jsonify({"error": "Token, Hub ID and Project ID are required"}), 400

    def generate():
        all_files = []
        all_folders = []
        folder_sheets = {}
        try:
            top_folders = api_get(token, f"{APS_BASE}/project/v1/hubs/{hub_id}/projects/{project_id}/topFolders").get("data", [])
            for folder in top_folders:
                fa = folder["attributes"]
                if fa.get("hidden"):
                    continue
                folder_name = fa.get("displayName", "")
                folder_path = f"{project_name} → {folder_name}"
                all_folders.append({
                    "folder_name": folder_name,
                    "folder_id": folder.get("id", ""),
                    "folder_path": folder_path,
                    "total_files": fa.get("objectCount", ""),
                    "created_by": fa.get("createUserName", ""),
                    "created_date": fa.get("createTime", ""),
                    "modified_by": fa.get("lastModifiedUserName", ""),
                    "modified_date": fa.get("lastModifiedTime", ""),
                    "web_view": folder.get("links", {}).get("webView", {}).get("href", "")
                })
                files = fetch_files_recursive(token, project_id, folder["id"], folder_path)
                all_files.extend(files)
                for f in files:
                    sheet_name = f.get("folder_path", folder_name).split("→")[-1].strip()[:31]
                    if sheet_name not in folder_sheets:
                        folder_sheets[sheet_name] = []
                    folder_sheets[sheet_name].append(f)
                yield f"data: {json.dumps({'status': 'processing', 'files': len(all_files)})}\n\n"

            three_token = data.get("token_3legged") or session.get("token_3legged")
            browser_token = data.get("token_browser", "").strip()

            issues = None
            if include_issues and three_token:
                yield f"data: {json.dumps({'status': 'processing', 'message': 'Fetching issues...'})}\n\n"
                issues = fetch_issues(three_token, project_id)
                yield f"data: {json.dumps({'status': 'processing', 'message': f'Found {len(issues)} issues.'})}\n\n"

            markups = None
            markup_token = browser_token or three_token
            if include_markups and markup_token:
                yield f"data: {json.dumps({'status': 'processing', 'message': 'Fetching markups...'})}\n\n"
                markups = fetch_all_markups(markup_token, project_id, all_files)
                yield f"data: {json.dumps({'status': 'processing', 'message': f'Found {len(markups)} markups.'})}\n\n"

            excel = generate_excel(all_files, all_folders, folder_sheets, hub_name, project_name,
                                   issues=issues, markups=markups)
            filename = f"{project_name}_Data.xlsx".replace(" ", "_")
            yield from stream_excel(excel, filename)
        except Exception as e:
            yield f"data: {json.dumps({'status': 'error', 'message': str(e)})}\n\n"

    return Response(stream_with_context(generate()), mimetype='text/event-stream')

if __name__ == "__main__":
    app.run(debug=False, host="0.0.0.0", port=int(os.environ.get("PORT", 5000)))
