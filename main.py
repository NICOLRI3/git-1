"""
工单台账自动化统计平台 —— FastAPI 后端服务
提供：
  GET  /               返回前端页面
  POST /api/upload     接收 Excel 台账 -> 统计 -> 存 SQLite -> 返回统计 JSON
  GET  /api/export     导出多 sheet 统计报表 Excel
  GET  /api/history    返回最近一次统计概览（历史对比演示）
"""
import os
import shutil
from datetime import datetime

from fastapi import FastAPI, UploadFile, File, HTTPException
from fastapi.responses import HTMLResponse, FileResponse
from fastapi.staticfiles import StaticFiles

import stats as stats_mod
import db as db_mod

app = FastAPI(title="工单台账自动化统计平台")
app.mount("/static", StaticFiles(directory="static"), name="static")

UPLOAD_DIR = "uploads"
os.makedirs(UPLOAD_DIR, exist_ok=True)
EXPORT_PATH = os.path.join(UPLOAD_DIR, "统计报表.xlsx")


@app.get("/", response_class=HTMLResponse)
def index():
    with open("static/index.html", encoding="utf-8") as f:
        return f.read()


@app.post("/api/upload")
async def upload(file: UploadFile = File(...)):
    if not file.filename.lower().endswith((".xlsx", ".xls")):
        raise HTTPException(400, "仅支持 Excel 文件 (.xlsx/.xls)")

    tmp = os.path.join(UPLOAD_DIR, file.filename)
    with open(tmp, "wb") as f:
        shutil.copyfileobj(file.file, f)

    try:
        df = stats_mod.load_and_clean(tmp)
        result = stats_mod.compute_stats(df)
    except Exception as e:
        raise HTTPException(500, f"统计失败：{e}")

    # 落库
    conn = db_mod.get_conn()
    db_mod.save_stats(conn, file.filename, result)
    conn.close()
    return result


@app.get("/api/history")
def history():
    conn = db_mod.get_conn()
    overview = {
        "total": db_mod.latest_stats(conn, "total"),
        "by_type": db_mod.latest_stats(conn, "by_type"),
        "close_rate": db_mod.latest_stats(conn, "close_rate"),
    }
    conn.close()
    return overview


@app.get("/api/export")
def export():
    # 取最近一次上传的文件重新统计并导出
    files = [f for f in os.listdir(UPLOAD_DIR) if f.lower().endswith((".xlsx", ".xls")) and f != "统计报表.xlsx"]
    if not files:
        raise HTTPException(404, "暂无上传记录，请先上传台账")
    latest = max(files, key=lambda f: os.path.getmtime(os.path.join(UPLOAD_DIR, f)))
    path = os.path.join(UPLOAD_DIR, latest)
    df = stats_mod.load_and_clean(path)
    result = stats_mod.compute_stats(df)
    stats_mod.export_excel(df, result, EXPORT_PATH)
    return FileResponse(
        EXPORT_PATH,
        filename=f"工单统计报表_{datetime.now():%Y%m%d_%H%M}.xlsx",
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="127.0.0.1", port=8000)
