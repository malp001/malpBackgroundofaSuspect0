import os
import sys
import json
import time
import secrets
import hashlib
import urllib.parse
import webbrowser
import threading
from typing import Dict, Any, Optional

from fastapi import FastAPI, HTTPException, Request, Response
from fastapi.responses import HTMLResponse, JSONResponse, RedirectResponse
from pydantic import BaseModel

from generator import build_docx

app = FastAPI(title="Criminal Record Profiling Form Web App")

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
STATIC_DIR = os.path.join(BASE_DIR, "static")
TEMPLATE_PATH = os.path.join(BASE_DIR, "template.docx")
SESSION_FILE = os.path.join(BASE_DIR, ".sessions.json")

# ==========================================
# AUTHENTICATION CREDENTIALS & SESSIONS
# ==========================================
# Username: plam888
# Password: SHA-256 hash of "888888"
# Note: Never sent to the client browser!
VALID_USERNAME = "plam888"
VALID_PASSWORD_HASH = "92925488b28ab12584ac8fcaa8a27a0f497b2c62940c8f4fbc8ef19ebc87c43e"

def load_sessions() -> Dict[str, Any]:
    if os.path.exists(SESSION_FILE):
        try:
            with open(SESSION_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}
    return {}

def save_sessions(sessions: Dict[str, Any]):
    try:
        with open(SESSION_FILE, "w", encoding="utf-8") as f:
            json.dump(sessions, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"Error saving sessions: {e}")

ACTIVE_SESSIONS = load_sessions()

def is_valid_session(token: Optional[str]) -> bool:
    if not token or token not in ACTIVE_SESSIONS:
        return False
    session = ACTIVE_SESSIONS[token]
    expires_at = session.get("expires_at", 0)
    if time.time() > expires_at:
        try:
            del ACTIVE_SESSIONS[token]
            save_sessions(ACTIVE_SESSIONS)
        except Exception:
            pass
        return False
    return True

def require_auth(request: Request):
    token = request.cookies.get("session_token")
    if not is_valid_session(token):
        raise HTTPException(status_code=401, detail="Unauthorized: กรุณาเข้าสู่ระบบก่อนใช้งาน")

# ==========================================
# PAGE ROUTES
# ==========================================
@app.get("/login", response_class=HTMLResponse)
async def serve_login(request: Request):
    token = request.cookies.get("session_token")
    if is_valid_session(token):
        return RedirectResponse(url="/", status_code=303)

    login_file = os.path.join(STATIC_DIR, "login.html")
    if not os.path.exists(login_file):
        raise HTTPException(status_code=404, detail="login.html not found")
    with open(login_file, "r", encoding="utf-8") as f:
        return HTMLResponse(content=f.read())

@app.get("/", response_class=HTMLResponse)
async def serve_index(request: Request):
    token = request.cookies.get("session_token")
    if not is_valid_session(token):
        return RedirectResponse(url="/login", status_code=303)

    index_file = os.path.join(STATIC_DIR, "index.html")
    if not os.path.exists(index_file):
        raise HTTPException(status_code=404, detail="index.html not found")
    with open(index_file, "r", encoding="utf-8") as f:
        return HTMLResponse(content=f.read())

# ==========================================
# AUTH API ENDPOINTS
# ==========================================
class LoginRequest(BaseModel):
    username: str
    password: str
    remember: bool = False

@app.post("/api/login")
async def api_login(req: LoginRequest):
    req_username = req.username.strip()
    req_password_hash = hashlib.sha256(req.password.encode("utf-8")).hexdigest()

    if req_username == VALID_USERNAME and req_password_hash == VALID_PASSWORD_HASH:
        token = secrets.token_hex(32)
        ttl = (30 * 86400) if req.remember else (24 * 3600)
        expires_at = time.time() + ttl

        ACTIVE_SESSIONS[token] = {
            "username": req_username,
            "created_at": time.time(),
            "expires_at": expires_at,
            "remember": req.remember
        }
        save_sessions(ACTIVE_SESSIONS)

        res = JSONResponse(content={"success": True, "message": "เข้าสู่ระบบสำเร็จ"})
        res.set_cookie(
            key="session_token",
            value=token,
            max_age=ttl,
            httponly=True,
            samesite="lax",
            path="/"
        )
        return res
    else:
        return JSONResponse(
            status_code=401,
            content={"success": False, "message": "ชื่อผู้ใช้งานหรือรหัสผ่านไม่ถูกต้อง กรุณาลองใหม่อีกครั้ง"}
        )

@app.get("/logout")
@app.post("/api/logout")
async def logout(request: Request):
    token = request.cookies.get("session_token")
    if token and token in ACTIVE_SESSIONS:
        try:
            del ACTIVE_SESSIONS[token]
            save_sessions(ACTIVE_SESSIONS)
        except Exception:
            pass
    res = RedirectResponse(url="/login", status_code=303)
    res.delete_cookie(key="session_token", path="/")
    return res

@app.get("/api/me")
async def get_current_user(request: Request):
    token = request.cookies.get("session_token")
    if is_valid_session(token):
        return {"authenticated": True, "username": ACTIVE_SESSIONS[token].get("username", VALID_USERNAME)}
    return JSONResponse(status_code=401, content={"authenticated": False})

# ==========================================
# DATA & EXPORT API ENDPOINTS
# ==========================================
class ExportRequest(BaseModel):
    data: Dict[str, Any]
    images: Dict[str, Optional[str]] = {}

@app.post("/api/export")
async def export_word(req: ExportRequest, request: Request):
    require_auth(request)
    try:
        data = req.data
        images = req.images or {}

        if not os.path.exists(TEMPLATE_PATH):
            raise HTTPException(status_code=500, detail="template.docx not found on server")

        docx_bytes = build_docx(TEMPLATE_PATH, data, images)

        title = data.get("title", "").strip()
        first_name = (data.get("firstname") or data.get("first_name") or "xxx").strip()
        last_name = (data.get("lastname") or data.get("last_name") or "").strip()
        
        raw_filename = f"แบบประวัติ_{title}{first_name}_{last_name}".strip("_") + ".docx"
        encoded_filename = urllib.parse.quote(raw_filename)

        headers = {
            "Content-Disposition": f"attachment; filename=\"profile.docx\"; filename*=UTF-8''{encoded_filename}",
            "Content-Type": "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        }

        return Response(content=docx_bytes, media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document", headers=headers)

    except Exception as e:
        print(f"Export error: {e}")
        import traceback
        traceback.print_exc()
        raise HTTPException(status_code=500, detail=str(e))

@app.get("/api/sample-data")
async def get_sample_data(request: Request):
    require_auth(request)
    return {
        "title": "นาย",
        "firstname": "xxx",
        "lastname": "xxx",
        "age": "xx",
        "cid": "x-xxxx-xxxxx-xx-x",
        "address_no": "xxx",
        "moo": "x",
        "soi": "xxx",
        "road": "xxx",
        "subdistrict": "xxx",
        "district": "xxx",
        "province": "xxx",
        "marital_status": "xxx",
        "nationality": "ไทย",
        "father_name": "xxx",
        "mother_name": "xxx",
        "phone": "xxx-xxxxxxx",
        "facebook": "xxx",
        "line_id": "xxx",
        "car": "xxx",
        "motorcycle": "xxx",
        "occupation": "xxx",
        "arrest_date": "xx xxx xxxx",
        "arrest_time": "xx.xx",
        "incident_place": "xxx",
        "arrest_details": "xxx",
        "charges": "xxx",
        "evidence": "xxx",
        "weapon": "xxx",
        "informant_name": "นายxxx xxx",
        "officer_rank": "ส.ต.ต.",
        "officer_name": "xxx",
        "officer_position": "xxx"
    }

def open_browser():
    time.sleep(1.2)
    webbrowser.open("http://localhost:8000/login")

if __name__ == "__main__":
    import uvicorn
    threading.Thread(target=open_browser, daemon=True).start()
    print("=================================================================")
    print("🚀 ระบบจัดทำแบบประวัติบุคคล สภ.บางปะกง (Criminal Profiling Web App)")
    print("🔐 หน้าเข้าสู่ระบบ (Login): http://localhost:8000/login")
    print("👤 ชื่อผู้ใช้ (Username): plam888")
    print("⚡ กด Ctrl + C เพื่อหยุดการทำงานของเซิร์ฟเวอร์")
    print("=================================================================")
    uvicorn.run(app, host="0.0.0.0", port=8000)
