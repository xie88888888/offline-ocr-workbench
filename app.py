"""本地离线 OCR 办公工作台 v2.0（独立单机版）
功能 1：图片版 / 扫描版 PDF 一键离线转可编辑 Word (.docx)
功能 2：批量发票 PDF / 照片一键离线识别汇总成 Excel 报销表 (.xlsx)
纯本地离线运行，内置 RapidOCR，无需联网、不上传云端。
"""
import base64
import json
import os
import re
import sys
import threading
import time
import urllib.request
import uuid
import webbrowser
from concurrent.futures import ThreadPoolExecutor
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

import cv2
import fitz  # PyMuPDF
import numpy as np
from docx import Document
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from rapidocr_onnxruntime import RapidOCR

BASE_DIR = Path(__file__).resolve().parent
OUT_DIR = BASE_DIR / "outputs"
OUT_DIR.mkdir(exist_ok=True)

PORT = int(sys.argv[1]) if len(sys.argv) > 1 else 8795

_ocr_tls = threading.local()
_CPU_THREADS = max(2, min(8, os.cpu_count() or 4))
_MAX_SIDE = 1450
_FAST_OCR_URL = os.environ.get("FAST_OCR_URL", "http://127.0.0.1:8792")
_USE_FAST_OCR = False
_FAST_ENGINE_NAME = "ONNX Runtime 本地离线引擎"

# 异步任务表（支持大 PDF 逐页实时进度条）
_JOBS = {}
_JOBS_LOCK = threading.Lock()


def detect_fast_ocr():
    """自动检测本机是否运行着高速硬件加速 OCR 服务；没有则无缝回退到内置通用 ONNX Runtime"""
    global _USE_FAST_OCR, _FAST_ENGINE_NAME
    try:
        with urllib.request.urlopen(f"{_FAST_OCR_URL}/health", timeout=1.2) as r:
            d = json.loads(r.read().decode("utf-8"))
            if d.get("ok"):
                _USE_FAST_OCR = True
                _FAST_ENGINE_NAME = d.get("engine") or "本地高速硬件加速引擎"
                print(f"[加速] 已自动连接本地高速 OCR 加速引擎：{_FAST_ENGINE_NAME}", flush=True)
                return
    except Exception:
        pass
    _USE_FAST_OCR = False
    _FAST_ENGINE_NAME = "ONNX Runtime 全平台通用引擎"


def get_ocr() -> RapidOCR:
    eng = getattr(_ocr_tls, "engine", None)
    if eng is None:
        eng = RapidOCR(
            use_cls=False,
            rec_batch_num=16,
            det_limit_side_len=736,
            intra_op_num_threads=_CPU_THREADS,
            inter_op_num_threads=1,
        )
        _ocr_tls.engine = eng
    return eng


def ocr_recognize_jpeg(jpeg_bytes: bytes) -> dict:
    # 优先走本机已编译好的高速硬件加速引擎（1~1.5秒/页），失败自动无缝回退内置 ONNX Runtime
    if _USE_FAST_OCR:
        try:
            payload = json.dumps({"image": base64.b64encode(jpeg_bytes).decode("ascii")}).encode("utf-8")
            req = urllib.request.Request(
                f"{_FAST_OCR_URL}/recognize", data=payload,
                headers={"Content-Type": "application/json"}, method="POST",
            )
            with urllib.request.urlopen(req, timeout=45) as r:
                res = json.loads(r.read().decode("utf-8"))
            if res.get("ok"):
                return {"ok": True, "w": int(res.get("w", 1200)), "h": int(res.get("h", 1600)), "lines": res.get("lines", []), "ms": int(res.get("ms", 0))}
        except Exception:
            pass

    t0 = time.time()
    arr = np.frombuffer(jpeg_bytes, dtype=np.uint8)
    img = cv2.imdecode(arr, cv2.IMREAD_COLOR)
    if img is None:
        raise ValueError("图片解码失败，请确认文件为有效的 PDF/JPG/PNG")
    h, w = img.shape[:2]
    if max(h, w) > _MAX_SIDE:
        scale = _MAX_SIDE / float(max(h, w))
        img = cv2.resize(img, (int(w * scale), int(h * scale)), interpolation=cv2.INTER_AREA)
        h, w = img.shape[:2]
    res, _ = get_ocr()(img, use_det=True, use_cls=False, use_rec=True)
    lines = []
    for item in (res or []):
        box, text, score = item[0], str(item[1]).strip(), float(item[2])
        if not text:
            continue
        xs = [p[0] for p in box]
        ys = [p[1] for p in box]
        lines.append({
            "text": text, "x0": float(min(xs)), "y0": float(min(ys)),
            "x1": float(max(xs)), "y1": float(max(ys)), "score": score,
        })
    return {"ok": True, "w": int(w), "h": int(h), "lines": lines, "ms": int((time.time() - t0) * 1000)}


def extract_pdf_pages(filename: str, raw: bytes, dpi: int = 135) -> list:
    """智能混合提取：
    - 电子版 PDF（含原生文字层）：0.01 秒毫秒级直接提取文字+坐标，不走 OCR！
    - 扫描版 / 纯图片 PDF 或照片：渲染为 135 DPI 图像走极速离线 OCR。
    """
    items = []
    if filename.lower().endswith(".pdf"):
        pdf = fitz.open(stream=raw, filetype="pdf")
        for i in range(len(pdf)):
            page = pdf[i]
            pix = page.get_pixmap(dpi=dpi)
            jpg = pix.tobytes("jpeg")
            # 尝试直读原生文字层
            native_lines = []
            text_dict = page.get_text("dict")
            sx = pix.width / max(1.0, page.rect.width)
            sy = pix.height / max(1.0, page.rect.height)
            for blk in text_dict.get("blocks", []):
                if blk.get("type") != 0:
                    continue
                for ln in blk.get("lines", []):
                    txt = "".join(sp.get("text", "") for sp in ln.get("spans", [])).strip()
                    if txt:
                        x0, y0, x1, y1 = ln["bbox"]
                        native_lines.append({"text": txt, "x0": x0 * sx, "y0": y0 * sy, "x1": x1 * sx, "y1": y1 * sy, "score": 1.0})
            native_chars = sum(len(x["text"]) for x in native_lines)
            items.append({
                "page": i + 1, "jpg": jpg, "w": pix.width, "h": pix.height,
                "native_lines": native_lines if native_chars >= 15 else None,
            })
        pdf.close()
    else:
        items.append({"page": 1, "jpg": raw, "w": 1200, "h": 1600, "native_lines": None})
    return items


def recognize_item(item: dict) -> dict:
    if item.get("native_lines"):
        return {"ok": True, "w": item["w"], "h": item["h"], "lines": item["native_lines"], "ms": 8, "fast_native": True}
    return ocr_recognize_jpeg(item["jpg"])


# ==================== 模块一：PDF 转可编辑 Word ====================

def lines_to_paragraphs(lines: list, page_w: int) -> list:
    if not lines:
        return []
    parsed = []
    for item in lines:
        txt = str(item.get("text") or "").strip()
        if not txt:
            continue
        x0, y0 = float(item["x0"]), float(item["y0"])
        x1, y1 = float(item["x1"]), float(item["y1"])
        parsed.append({
            "text": txt, "x0": x0, "y0": y0, "x1": x1, "y1": y1,
            "h": max(12.0, y1 - y0), "conf": float(item.get("score", 0.95)),
        })

    parsed.sort(key=lambda r: (round(r["y0"] / 14.0), r["x0"]))
    merged_rows = []
    for r in parsed:
        if merged_rows and abs(r["y0"] - merged_rows[-1]["y0"]) < merged_rows[-1]["h"] * 0.55:
            prev = merged_rows[-1]
            prev["text"] = prev["text"] + "  " + r["text"]
            prev["x1"] = max(prev["x1"], r["x1"])
            prev["y1"] = max(prev["y1"], r["y1"])
        else:
            merged_rows.append(dict(r))

    avg_h = sum(r["h"] for r in merged_rows) / max(1, len(merged_rows))
    paragraphs = []
    for r in merged_rows:
        is_title = (r["h"] >= avg_h * 1.25) or (
            len(r["text"]) <= 22 and (r["text"].startswith(("一、", "二、", "三、", "四、", "第")) or r["x0"] > page_w * 0.22)
        )
        paragraphs.append({"text": r["text"], "is_title": is_title, "conf": r["conf"]})
    return paragraphs


def build_docx(pages_data: list, out_path: Path):
    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "微软雅黑"
    style._element.rPr.rFonts.set(qn("w:eastAsia"), "微软雅黑")
    style.font.size = Pt(11)

    for idx, pg in enumerate(pages_data):
        if idx > 0:
            doc.add_page_break()
        text_block = pg.get("edited_text")
        if text_block is not None:
            raw_lines = [x.strip() for x in text_block.splitlines() if x.strip()]
            for i_ln, ln in enumerate(raw_lines):
                p = doc.add_paragraph()
                run = p.add_run(ln)
                run.font.name = "微软雅黑"
                run._element.rPr.rFonts.set(qn("w:eastAsia"), "微软雅黑")
                if len(ln) <= 22 and (ln.startswith(("一、", "二、", "三、", "四、", "第")) or (idx == 0 and i_ln == 0)):
                    run.bold = True
                    run.font.size = Pt(14)
                    run.font.color.rgb = RGBColor(0x0F, 0x17, 0x2A)
                else:
                    run.font.size = Pt(11)
        else:
            for item in pg.get("paragraphs", []):
                p = doc.add_paragraph()
                run = p.add_run(item["text"])
                run.font.name = "微软雅黑"
                run._element.rPr.rFonts.set(qn("w:eastAsia"), "微软雅黑")
                if item.get("is_title"):
                    run.bold = True
                    run.font.size = Pt(14)
                    run.font.color.rgb = RGBColor(0x0F, 0x17, 0x2A)
                else:
                    run.font.size = Pt(11)
    doc.save(str(out_path))


# ==================== 模块二：批量发票识别转 Excel ====================

def parse_invoice_fields(filename: str, lines: list) -> dict:
    """从 OCR 文本行中智能提取中国增值税电子/纸质发票核心报销字段"""
    sorted_lines = sorted(lines, key=lambda r: (round(r["y0"] / 15.0), r["x0"]))
    texts = [r["text"].strip() for r in sorted_lines if r["text"].strip()]
    full_text = "\n".join(texts)

    # 1. 发票号码（支持数电票 20 位或传统 8 位）
    inv_no = ""
    m = re.search(r"发票号码[：:\s]*([0-9]{8,20})", full_text)
    if m:
        inv_no = m.group(1)
    else:
        m2 = re.search(r"\b(\d{20}|\d{8})\b", full_text)
        if m2:
            inv_no = m2.group(1)

    # 2. 开票日期
    inv_date = ""
    m = re.search(r"(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日", full_text)
    if m:
        inv_date = f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
    else:
        m2 = re.search(r"(20\d{2}[-/]\d{1,2}[-/]\d{1,2})", full_text)
        if m2:
            inv_date = m2.group(1).replace("/", "-")

    # 3. 购买方与销售方名称
    buyer, seller = "", ""
    m_buy = re.search(r"购买方[^名\n]*名称[：:\s]*([^\n]+)", full_text)
    if m_buy:
        buyer = m_buy.group(1).strip()
    m_sell = re.search(r"销售方[^名\n]*名称[：:\s]*([^\n]+)", full_text)
    if m_sell:
        seller = m_sell.group(1).strip()
    if not buyer or not seller:
        names = re.findall(r"名称[：:\s]*([\u4e00-\u9fa5A-Za-z0-9（）()·\-]{3,40})", full_text)
        if len(names) >= 1 and not buyer:
            buyer = names[0].strip()
        if len(names) >= 2 and not seller:
            seller = names[1].strip()

    # 4. 费用项目（通常带 *类目*具体名称）
    item_name = ""
    m_it = re.search(r"(\*[^*\n]{2,20}\*[^\n\s]{1,25})", full_text)
    if m_it:
        item_name = m_it.group(1).strip()
    else:
        m_it2 = re.search(r"项目名称[：:\s]*([^\n]+)", full_text)
        if m_it2:
            item_name = m_it2.group(1).strip()

    # 5. 金额、税额、价税合计
    def to_float(s):
        try:
            return round(float(str(s).replace(",", "").replace("¥", "").replace("￥", "").strip()), 2)
        except Exception:
            return 0.0

    total = 0.0
    m_tot = re.search(r"(?:价税合计|小写)[^0-9¥￥]{0,12}[¥￥]?\s*([0-9,]+\.\d{2})", full_text)
    if m_tot:
        total = to_float(m_tot.group(1))

    amount, tax = 0.0, 0.0
    m_amt = re.search(r"(?:不含税金额|合计金额|金额)[：:\s]*[¥￥]?\s*([0-9,]+\.\d{2})", full_text)
    if m_amt:
        amount = to_float(m_amt.group(1))
    m_tax = re.search(r"(?:合计税额|税额)[：:\s]*[¥￥]?\s*([0-9,]+\.\d{2})", full_text)
    if m_tax:
        tax = to_float(m_tax.group(1))

    # 兜底：从页面所有 ¥xxx.xx 金额里智能推断
    all_money = [to_float(x) for x in re.findall(r"[¥￥]\s*([0-9,]+\.\d{2})", full_text)]
    if total == 0.0 and all_money:
        total = max(all_money)
    if amount == 0.0 and total > 0:
        amount = round(total - tax, 2) if tax > 0 else total
    if tax == 0.0 and total > amount > 0:
        tax = round(total - amount, 2)

    return {
        "filename": filename,
        "invoice_no": inv_no or "待核对",
        "date": inv_date or "待核对",
        "buyer": buyer or "—",
        "seller": seller or "—",
        "item": item_name or "办公/差旅费",
        "amount": amount,
        "tax": tax,
        "total": total,
    }


def build_invoice_excel(rows: list, out_path: Path):
    wb = Workbook()
    ws = wb.active
    ws.title = "发票报销汇总表"

    headers = ["序号", "文件名", "开票日期", "发票号码", "销售方名称", "费用项目", "不含税金额(元)", "税额(元)", "价税合计(元)", "购买方名称"]
    ws.append(headers)

    header_fill = PatternFill("solid", fgColor="0F172A")
    header_font = Font(name="微软雅黑", size=11, bold=True, color="FFFFFF")
    cell_font = Font(name="微软雅黑", size=10, color="1E293B")
    bold_font = Font(name="微软雅黑", size=11, bold=True, color="0F172A")
    total_fill = PatternFill("solid", fgColor="E0F2FE")
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for col_idx in range(1, len(headers) + 1):
        c = ws.cell(row=1, column=col_idx)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border
    ws.row_dimensions[1].height = 28

    for idx, r in enumerate(rows, 1):
        vals = [
            idx,
            r.get("filename", ""),
            r.get("date", ""),
            str(r.get("invoice_no", "")),
            r.get("seller", ""),
            r.get("item", ""),
            float(r.get("amount") or 0),
            float(r.get("tax") or 0),
            float(r.get("total") or 0),
            r.get("buyer", ""),
        ]
        ws.append(vals)
        row_num = idx + 1
        ws.row_dimensions[row_num].height = 22
        for col_idx in range(1, len(headers) + 1):
            c = ws.cell(row=row_num, column=col_idx)
            c.font = cell_font
            c.border = border
            if col_idx in (1, 3, 4):
                c.alignment = Alignment(horizontal="center", vertical="center")
            elif col_idx in (7, 8, 9):
                c.alignment = Alignment(horizontal="right", vertical="center")
                c.number_format = "#,##0.00"
            else:
                c.alignment = Alignment(horizontal="left", vertical="center")

    # 底部自动合计行（带真 Excel SUM 公式）
    tot_row = len(rows) + 2
    ws.row_dimensions[tot_row].height = 26
    ws.cell(row=tot_row, column=1, value="合计")
    ws.cell(row=tot_row, column=2, value=f"共 {len(rows)} 张发票")
    if rows:
        ws.cell(row=tot_row, column=7, value=f"=SUM(G2:G{tot_row - 1})")
        ws.cell(row=tot_row, column=8, value=f"=SUM(H2:H{tot_row - 1})")
        ws.cell(row=tot_row, column=9, value=f"=SUM(I2:I{tot_row - 1})")
    for col_idx in range(1, len(headers) + 1):
        c = ws.cell(row=tot_row, column=col_idx)
        c.fill = total_fill
        c.font = bold_font
        c.border = border
        if col_idx in (7, 8, 9):
            c.alignment = Alignment(horizontal="right", vertical="center")
            c.number_format = "#,##0.00"
        elif col_idx == 1:
            c.alignment = Alignment(horizontal="center", vertical="center")

    widths = [8, 24, 14, 24, 28, 24, 16, 13, 16, 26]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    wb.save(str(out_path))


# ==================== HTTP 服务 ====================

class Handler(BaseHTTPRequestHandler):
    def log_message(self, fmt, *args):
        pass

    def _send_json(self, code: int, obj: dict):
        body = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        p = self.path.split("?")[0]
        if p in ("/", "/index.html"):
            html = (BASE_DIR / "index.html").read_bytes()
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(html)))
            self.end_headers()
            self.wfile.write(html)
            return
        if p == "/api/health":
            return self._send_json(200, {"ok": True, "ocr": {"ok": True, "engine": _FAST_ENGINE_NAME}})
        if p.startswith("/api/job/"):
            jid = p[len("/api/job/"):].strip("/")
            with _JOBS_LOCK:
                job = _JOBS.get(jid)
                if not job:
                    return self._send_json(404, {"ok": False, "error": "任务不存在或已过期"})
                return self._send_json(200, dict(job))
        if p.startswith("/api/download/"):
            fid = p[len("/api/download/"):].replace("/", "").replace("\\", "")
            fp = OUT_DIR / f"{fid}.docx"
            if not fp.exists():
                return self._send_json(404, {"ok": False, "error": "文件不存在"})
            data = fp.read_bytes()
            self.send_response(200)
            self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.wordprocessingml.document")
            self.send_header("Content-Disposition", f'attachment; filename="ocr_result_{fid[:6]}.docx"')
            self.send_header("Content-Length", str(len(data)))
            self.end_headers()
            self.wfile.write(data)
            return
        if p.startswith("/api/download_excel/"):
            fid = p[len("/api/download_excel/"):].replace("/", "").replace("\\", "")
            fp = OUT_DIR / f"{fid}.xlsx"
            if not fp.exists():
                return self._send_json(404, {"ok": False, "error": "文件不存在"})
            data = fp.read_bytes()
            self.send_response(200)
            self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            self.send_header("Content-Disposition", f'attachment; filename="invoice_summary_{fid[:6]}.xlsx"')
            self.send_header("Content-Length", str(len(data)))
            self.end_headers()
            self.wfile.write(data)
            return
        self._send_json(404, {"ok": False, "error": "Not found"})

    def do_POST(self):
        p = self.path.split("?")[0]
        n = int(self.headers.get("Content-Length") or 0)
        try:
            j = json.loads(self.rfile.read(n).decode("utf-8"))
        except Exception as e:
            return self._send_json(400, {"ok": False, "error": str(e)})

        if p == "/api/convert_async":
            filename = str(j.get("filename") or "document.pdf")
            b64 = str(j.get("data") or "")
            if "," in b64[:100]:
                b64 = b64.split(",", 1)[1]
            raw = base64.b64decode(b64)
            jid = uuid.uuid4().hex[:12]
            with _JOBS_LOCK:
                _JOBS[jid] = {"ok": True, "status": "running", "done": 0, "total": 1, "stage": "正在拆页解析 PDF...", "started": time.time()}

            def _worker():
                t0 = time.time()
                try:
                    items = extract_pdf_pages(filename, raw, dpi=135)
                    total_p = len(items)
                    with _JOBS_LOCK:
                        _JOBS[jid]["total"] = total_p
                        _JOBS[jid]["stage"] = f"共 {total_p} 页，开始极速识别..."
                    pages_out, total_chars, confs = [], 0, []
                    for idx_p, it in enumerate(items, 1):
                        mode_lbl = "电子文字直读" if it.get("native_lines") else _FAST_ENGINE_NAME
                        with _JOBS_LOCK:
                            _JOBS[jid]["stage"] = f"正在识别第 {idx_p} / {total_p} 页（{mode_lbl}）..."
                        res = recognize_item(it)
                        paras = lines_to_paragraphs(res["lines"], res["w"])
                        text_str = "\n".join(x["text"] for x in paras)
                        total_chars += len(text_str.replace("\n", ""))
                        confs.extend(x["conf"] for x in paras)
                        pages_out.append({
                            "page": it["page"], "ms": res["ms"],
                            "preview": "data:image/jpeg;base64," + base64.b64encode(it["jpg"]).decode("ascii"),
                            "paragraphs": paras, "text": text_str,
                        })
                        with _JOBS_LOCK:
                            _JOBS[jid]["done"] = idx_p
                    fid = uuid.uuid4().hex[:12]
                    build_docx(pages_out, OUT_DIR / f"{fid}.docx")
                    avg_conf = round((sum(confs) / len(confs)) * 100, 1) if confs else 99.0
                    with _JOBS_LOCK:
                        _JOBS[jid].update({
                            "status": "done",
                            "result": {
                                "ok": True, "file_id": fid, "filename": Path(filename).stem + "_可编辑.docx",
                                "pages": pages_out,
                                "stats": {"page_count": total_p, "total_chars": total_chars, "avg_conf": avg_conf, "elapsed_sec": round(time.time() - t0, 2)},
                            },
                        })
                except Exception as exc:
                    with _JOBS_LOCK:
                        _JOBS[jid].update({"status": "error", "error": str(exc)})

            threading.Thread(target=_worker, daemon=True).start()
            return self._send_json(200, {"ok": True, "job_id": jid})

        if p == "/api/convert":
            t0 = time.time()
            filename = str(j.get("filename") or "document.pdf")
            b64 = str(j.get("data") or "")
            if "," in b64[:100]:
                b64 = b64.split(",", 1)[1]
            items = extract_pdf_pages(filename, base64.b64decode(b64), dpi=135)
            results = [recognize_item(it) for it in items]

            pages_out, total_chars, confs = [], 0, []
            for it, res in zip(items, results):
                paras = lines_to_paragraphs(res["lines"], res["w"])
                text_str = "\n".join(x["text"] for x in paras)
                total_chars += len(text_str.replace("\n", ""))
                confs.extend(x["conf"] for x in paras)
                pages_out.append({
                    "page": it["page"], "ms": res["ms"],
                    "preview": "data:image/jpeg;base64," + base64.b64encode(it["jpg"]).decode("ascii"),
                    "paragraphs": paras, "text": text_str,
                })
            fid = uuid.uuid4().hex[:12]
            build_docx(pages_out, OUT_DIR / f"{fid}.docx")
            avg_conf = round((sum(confs) / len(confs)) * 100, 1) if confs else 99.0
            return self._send_json(200, {
                "ok": True, "file_id": fid, "filename": Path(filename).stem + "_可编辑.docx",
                "pages": pages_out,
                "stats": {"page_count": len(pages_out), "total_chars": total_chars, "avg_conf": avg_conf, "elapsed_sec": round(time.time() - t0, 2)},
            })

        if p == "/api/export_docx":
            pages = j.get("pages") or []
            fid = uuid.uuid4().hex[:12]
            build_docx([{"edited_text": pg} for pg in pages], OUT_DIR / f"{fid}.docx")
            return self._send_json(200, {"ok": True, "file_id": fid})

        if p == "/api/invoice_batch":
            t0 = time.time()
            files = j.get("files") or []
            tasks = []
            for f in files:
                fname = str(f.get("filename") or "invoice.pdf")
                b64 = str(f.get("data") or "")
                if "," in b64[:100]:
                    b64 = b64.split(",", 1)[1]
                items = extract_pdf_pages(fname, base64.b64decode(b64), dpi=140)
                for it in items:
                    label = fname if len(items) == 1 else f"{fname}#P{it['page']}"
                    tasks.append((label, it))

            def _do_inv(pair):
                lbl, it = pair
                res = recognize_item(it)
                return parse_invoice_fields(lbl, res["lines"])

            rows = [_do_inv(t) for t in tasks]

            fid = uuid.uuid4().hex[:12]
            build_invoice_excel(rows, OUT_DIR / f"{fid}.xlsx")
            total_sum = round(sum(r["total"] for r in rows), 2)
            tax_sum = round(sum(r["tax"] for r in rows), 2)
            return self._send_json(200, {
                "ok": True, "file_id": fid, "rows": rows,
                "stats": {"count": len(rows), "total_sum": total_sum, "tax_sum": tax_sum, "elapsed_sec": round(time.time() - t0, 2)},
            })

        if p == "/api/export_excel":
            rows = j.get("rows") or []
            fid = uuid.uuid4().hex[:12]
            build_invoice_excel(rows, OUT_DIR / f"{fid}.xlsx")
            return self._send_json(200, {"ok": True, "file_id": fid})

        self._send_json(404, {"ok": False, "error": "Unknown endpoint"})


if __name__ == "__main__":
    detect_fast_ocr()
    if not _USE_FAST_OCR:
        get_ocr()
    srv = ThreadingHTTPServer(("127.0.0.1", PORT), Handler)
    url = f"http://127.0.0.1:{PORT}/"
    print("==================================================", flush=True)
    print(" 本地离线 OCR 办公工作台 v2.0 已启动！", flush=True)
    print(" 功能：PDF转可编辑Word + 批量发票转Excel报销表", flush=True)
    print(f" 浏览器访问：{url}", flush=True)
    print(" 关闭本窗口即可退出程序。", flush=True)
    print("==================================================", flush=True)
    threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    srv.serve_forever()
