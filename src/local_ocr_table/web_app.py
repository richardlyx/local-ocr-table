#!/usr/bin/env python3
from __future__ import annotations

import io
import html
import json
import mimetypes
import os
import re
import shutil
import subprocess
import sys
import time
import uuid
from contextlib import redirect_stdout, redirect_stderr
from email.parser import BytesParser
from email.policy import default
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, quote, urlparse


# Support both normal Python and PyInstaller bundled environments
if getattr(sys, 'frozen', False):
    _BASE = Path(sys._MEIPASS)
    ROOT = _BASE / "local_ocr_table"
    PROJECT_ROOT = ROOT.parent
else:
    ROOT = Path(__file__).resolve().parent
    PROJECT_ROOT = ROOT.parent
SCRIPT = ROOT / "scripts" / "local_ocr_to_excel.py"
DEFAULT_OUTPUT_ROOT = PROJECT_ROOT / "outputs" / "local_ocr_table_web"
OUTPUT_ROOT = Path(os.environ.get("LOCAL_OCR_OUTPUT_ROOT", DEFAULT_OUTPUT_ROOT)).expanduser()
UPLOAD_ROOT = OUTPUT_ROOT / "uploads"
EXPORT_ROOT = OUTPUT_ROOT / "exports"

MAX_UPLOAD_BYTES = 250 * 1024 * 1024
ALLOWED_EXTENSIONS = {".png", ".jpg", ".jpeg", ".webp", ".tif", ".tiff", ".bmp"}


HTML = r"""<!doctype html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>本地 OCR 表格整理工具</title>
  <style>
    :root {
      color-scheme: light;
      --bg: #f7f8fb;
      --ink: #172033;
      --muted: #667085;
      --line: #d8dee8;
      --panel: #ffffff;
      --brand: #176b87;
      --brand-strong: #0e4f63;
      --accent: #c65f2c;
      --ok: #1f7a4d;
      --warn: #a15c07;
      --danger: #b42318;
      --shadow: 0 18px 48px rgba(23, 32, 51, .10);
      font-family: Inter, ui-sans-serif, system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      min-height: 100vh;
      background:
        linear-gradient(180deg, rgba(23, 107, 135, .10), transparent 330px),
        var(--bg);
      color: var(--ink);
    }
    header {
      border-bottom: 1px solid rgba(216, 222, 232, .8);
      background: rgba(255, 255, 255, .72);
      backdrop-filter: blur(14px);
      position: sticky;
      top: 0;
      z-index: 3;
    }
    .bar {
      max-width: 1180px;
      margin: 0 auto;
      padding: 18px 24px;
      display: flex;
      justify-content: space-between;
      gap: 18px;
      align-items: center;
    }
    .brand {
      display: flex;
      align-items: center;
      gap: 12px;
      min-width: 0;
    }
    .mark {
      width: 38px;
      height: 38px;
      border-radius: 8px;
      display: grid;
      place-items: center;
      background: var(--brand);
      color: white;
      font-weight: 800;
      letter-spacing: 0;
      flex: 0 0 auto;
    }
    h1 {
      font-size: 20px;
      line-height: 1.2;
      margin: 0;
      letter-spacing: 0;
    }
    .sub {
      color: var(--muted);
      font-size: 13px;
      margin-top: 3px;
    }
    .shell {
      max-width: 1180px;
      margin: 0 auto;
      padding: 28px 24px 48px;
      display: grid;
      grid-template-columns: minmax(0, 1.35fr) minmax(310px, .65fr);
      gap: 22px;
    }
    section, aside {
      background: var(--panel);
      border: 1px solid var(--line);
      border-radius: 8px;
      box-shadow: var(--shadow);
    }
    .main-panel { padding: 22px; }
    .side-panel { padding: 18px; align-self: start; }
    .dropzone {
      border: 2px dashed #9fb4c1;
      background: #f5fafc;
      border-radius: 8px;
      min-height: 220px;
      display: grid;
      place-items: center;
      text-align: center;
      padding: 28px;
      transition: border-color .15s ease, background .15s ease, transform .15s ease;
    }
    .dropzone.dragging {
      border-color: var(--brand);
      background: #eaf6f9;
      transform: translateY(-1px);
    }
    .dropzone input { display: none; }
    .upload-title {
      font-weight: 760;
      font-size: 22px;
      margin: 0 0 8px;
    }
    .upload-copy {
      margin: 0;
      color: var(--muted);
      font-size: 14px;
      line-height: 1.6;
    }
    .toolbar {
      margin-top: 18px;
      display: grid;
      grid-template-columns: 1fr auto auto;
      gap: 12px;
      align-items: end;
    }
    label {
      display: block;
      color: #344054;
      font-size: 13px;
      font-weight: 650;
      margin-bottom: 7px;
    }
    select, input[type="text"] {
      width: 100%;
      height: 40px;
      border: 1px solid var(--line);
      border-radius: 7px;
      background: white;
      padding: 0 12px;
      color: var(--ink);
      font-size: 14px;
    }
    button, .download {
      height: 40px;
      border: 0;
      border-radius: 7px;
      padding: 0 15px;
      background: var(--brand);
      color: white;
      font-size: 14px;
      font-weight: 720;
      cursor: pointer;
      text-decoration: none;
      display: inline-flex;
      align-items: center;
      justify-content: center;
      gap: 8px;
      white-space: nowrap;
    }
    button.secondary {
      background: #eef2f6;
      color: #26364a;
      border: 1px solid var(--line);
    }
    button:disabled {
      opacity: .55;
      cursor: not-allowed;
    }
    .files {
      margin-top: 18px;
      display: grid;
      gap: 8px;
    }
    .file {
      border: 1px solid #e4e9f1;
      border-radius: 7px;
      padding: 10px 12px;
      display: grid;
      grid-template-columns: minmax(0, 1fr) auto;
      gap: 12px;
      align-items: center;
      background: #fff;
    }
    .file-name {
      min-width: 0;
      overflow: hidden;
      text-overflow: ellipsis;
      white-space: nowrap;
      font-weight: 620;
    }
    .file-meta {
      color: var(--muted);
      font-size: 12px;
      white-space: nowrap;
    }
    .progress {
      margin-top: 18px;
      height: 10px;
      border-radius: 999px;
      overflow: hidden;
      background: #edf1f7;
    }
    .progress > div {
      width: 0%;
      height: 100%;
      background: linear-gradient(90deg, var(--brand), var(--accent));
      transition: width .25s ease;
    }
    .result {
      margin-top: 18px;
      border: 1px solid #caead7;
      background: #f0fbf4;
      border-radius: 8px;
      padding: 14px;
      display: none;
    }
    .result strong { color: var(--ok); }
    .download-hint {
      margin-top: 10px;
      color: #1f7a4d;
      font-size: 13px;
      font-weight: 650;
      display: none;
    }
    .error {
      margin-top: 18px;
      border: 1px solid #f4c7c3;
      background: #fff4f2;
      color: var(--danger);
      border-radius: 8px;
      padding: 14px;
      display: none;
      white-space: pre-wrap;
    }
    .log {
      margin-top: 18px;
      background: #111827;
      color: #d1d5db;
      border-radius: 8px;
      padding: 14px;
      min-height: 150px;
      max-height: 280px;
      overflow: auto;
      font: 12px/1.55 ui-monospace, SFMono-Regular, Menlo, Consolas, monospace;
      white-space: pre-wrap;
    }
    .side-title {
      margin: 0 0 12px;
      font-size: 15px;
      font-weight: 780;
    }
    .steps {
      display: grid;
      gap: 10px;
      margin: 0;
      padding: 0;
      list-style: none;
    }
    .steps li {
      border: 1px solid #e4e9f1;
      border-radius: 7px;
      padding: 11px 12px;
      color: #344054;
      font-size: 13px;
      line-height: 1.45;
      background: #fbfcfe;
    }
    .badge {
      display: inline-flex;
      align-items: center;
      height: 24px;
      padding: 0 9px;
      border-radius: 999px;
      background: #e7f3f6;
      color: var(--brand-strong);
      font-weight: 760;
      font-size: 12px;
      margin-bottom: 8px;
    }
    .health {
      display: grid;
      gap: 8px;
      margin-top: 18px;
    }
    .health div {
      display: flex;
      justify-content: space-between;
      gap: 12px;
      border-top: 1px solid #edf1f7;
      padding-top: 8px;
      color: var(--muted);
      font-size: 13px;
    }
    .health b { color: var(--ink); }
    @media (max-width: 900px) {
      .shell { grid-template-columns: 1fr; padding: 18px 14px 34px; }
      .bar { padding: 14px; }
      .toolbar { grid-template-columns: 1fr; }
      button, .download { width: 100%; }
    }
  </style>
</head>
<body>
  <header>
    <div class="bar">
      <div class="brand">
        <div class="mark">OCR</div>
        <div>
          <h1>本地 OCR 表格整理工具</h1>
          <div class="sub">图片表格转 Excel，识别、分段、校验和导出都在本机完成</div>
        </div>
      </div>
    </div>
  </header>

  <main class="shell">
    <section class="main-panel">
      <label class="dropzone" id="dropzone">
        <input id="fileInput" type="file" accept="image/*" multiple>
        <div>
          <p class="upload-title">拖入报价清单截图</p>
          <p class="upload-copy">支持 PNG、JPG、WEBP、TIFF、BMP。长图和多张图片会按来源分别识别，再汇总到同一个 Excel。</p>
        </div>
      </label>

      <div class="toolbar">
        <div>
          <label for="engine">OCR 引擎</label>
          <select id="engine">
            <option value="auto">自动选择（推荐）</option>
            <option value="vision">macOS Vision</option>
            <option value="tesseract">Tesseract</option>
          </select>
        </div>
        <button class="secondary" id="clearBtn" type="button">清空</button>
        <button id="runBtn" type="button" disabled>开始生成 Excel</button>
      </div>

      <div class="files" id="files"></div>
      <div class="progress"><div id="progress"></div></div>
      <div class="result" id="result"></div>
      <div class="error" id="error"></div>
      <div class="log" id="log">等待上传图片...</div>
    </section>

    <aside class="side-panel">
      <span class="badge">Local only</span>
      <h2 class="side-title">处理流程</h2>
      <ul class="steps">
        <li>1. 本地 OCR 提取文字、坐标和置信度。</li>
        <li>2. 按坐标分行，识别表头、楼层/区域和记录起始。</li>
        <li>3. 清洗字段并生成结构化表格。</li>
        <li>4. 低置信度或缺失字段自动标注“待核对”。</li>
        <li>5. 导出 Excel，包含结构化表格、原始 OCR、按行分段和说明页。</li>
      </ul>
      <div class="health" id="health">
        <div><span>服务状态</span><b>检测中</b></div>
      </div>
    </aside>
  </main>

  <script>
    const input = document.getElementById('fileInput');
    const dropzone = document.getElementById('dropzone');
    const filesBox = document.getElementById('files');
    const runBtn = document.getElementById('runBtn');
    const clearBtn = document.getElementById('clearBtn');
    const engine = document.getElementById('engine');
    const log = document.getElementById('log');
    const error = document.getElementById('error');
    const result = document.getElementById('result');
    const progress = document.getElementById('progress');
    const health = document.getElementById('health');
    let files = [];

    function formatSize(bytes) {
      if (bytes < 1024) return bytes + ' B';
      if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(1) + ' KB';
      return (bytes / 1024 / 1024).toFixed(1) + ' MB';
    }

    function renderFiles() {
      filesBox.innerHTML = '';
      for (const file of files) {
        const row = document.createElement('div');
        row.className = 'file';
        row.innerHTML = `<div class="file-name">${escapeHtml(file.name)}</div><div class="file-meta">${formatSize(file.size)}</div>`;
        filesBox.appendChild(row);
      }
      runBtn.disabled = files.length === 0;
      log.textContent = files.length ? `已选择 ${files.length} 张图片。` : '等待上传图片...';
    }

    function escapeHtml(text) {
      return text.replace(/[&<>"']/g, ch => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[ch]));
    }

    input.addEventListener('change', () => {
      files = Array.from(input.files || []);
      renderFiles();
    });

    ['dragenter', 'dragover'].forEach(name => {
      dropzone.addEventListener(name, event => {
        event.preventDefault();
        dropzone.classList.add('dragging');
      });
    });
    ['dragleave', 'drop'].forEach(name => {
      dropzone.addEventListener(name, event => {
        event.preventDefault();
        dropzone.classList.remove('dragging');
      });
    });
    dropzone.addEventListener('drop', event => {
      files = Array.from(event.dataTransfer.files || []).filter(file => file.type.startsWith('image/'));
      renderFiles();
    });

    clearBtn.addEventListener('click', () => {
      files = [];
      input.value = '';
      result.style.display = 'none';
      error.style.display = 'none';
      progress.style.width = '0%';
      renderFiles();
    });

    runBtn.addEventListener('click', async () => {
      if (!files.length) return;
      runBtn.disabled = true;
      result.style.display = 'none';
      error.style.display = 'none';
      progress.style.width = '16%';
      log.textContent = '上传到本地服务中...';
      const form = new FormData();
      files.forEach(file => form.append('images', file));
      form.append('engine', engine.value);
      try {
        progress.style.width = '36%';
        log.textContent += '\n正在执行 OCR 和表格清洗，长图可能需要几十秒...';
        const response = await fetch('/api/process', { method: 'POST', body: form });
        progress.style.width = '78%';
        const payload = await response.json();
        if (!response.ok || !payload.ok) throw new Error(payload.error || '生成失败');
        progress.style.width = '100%';
        log.textContent = payload.log || '完成。';
        result.innerHTML = `
          <strong>Excel 已生成。</strong>
          <br><br>
          <a class="download" id="downloadLink" href="${payload.download_url}">下载 ${escapeHtml(payload.filename)}</a>
          <div class="download-hint" id="downloadHint">已触发下载，请查看浏览器下载记录或下载文件夹。</div>
        `;
        result.style.display = 'block';
        const downloadLink = document.getElementById('downloadLink');
        const downloadHint = document.getElementById('downloadHint');
        downloadLink.addEventListener('click', () => {
          downloadHint.style.display = 'block';
          downloadLink.textContent = '已触发下载，再次点击可重新下载';
        });
      } catch (err) {
        progress.style.width = '0%';
        error.textContent = err.message || String(err);
        error.style.display = 'block';
        log.textContent += '\n处理失败。';
      } finally {
        runBtn.disabled = files.length === 0;
      }
    });

    async function loadHealth() {
      try {
        const response = await fetch('/api/health');
        const payload = await response.json();
        health.innerHTML = `
          <div><span>服务状态</span><b>${payload.ok ? '正常' : '异常'}</b></div>
          <div><span>Vision OCR</span><b>${payload.vision ? '可用' : '待编译/检测'}</b></div>
          <div><span>Tesseract</span><b>${payload.tesseract ? '可用' : '可选，未安装'}</b></div>
          <div><span>输出目录</span><b>${escapeHtml(payload.output_dir)}</b></div>
        `;
      } catch {
        health.innerHTML = '<div><span>服务状态</span><b>异常</b></div>';
      }
    }
    loadHealth();
  </script>
</body>
</html>
"""


def safe_name(filename: str) -> str:
    base = Path(filename).name
    base = re.sub(r"[^\w.\-\u4e00-\u9fff]+", "_", base)
    return base or f"image_{int(time.time())}.png"


def parse_multipart(handler: BaseHTTPRequestHandler) -> tuple[dict[str, list[bytes]], dict[str, list[str]]]:
    content_type = handler.headers.get("Content-Type", "")
    content_length = int(handler.headers.get("Content-Length", "0"))
    if content_length > MAX_UPLOAD_BYTES:
        raise ValueError("上传文件过大")
    body = handler.rfile.read(content_length)
    message = BytesParser(policy=default).parsebytes(
        f"Content-Type: {content_type}\r\nMIME-Version: 1.0\r\n\r\n".encode() + body
    )
    files: dict[str, list[bytes]] = {}
    fields: dict[str, list[str]] = {}
    if not message.is_multipart():
        return files, fields
    for part in message.iter_parts():
        disposition = part.get("Content-Disposition", "")
        if "form-data" not in disposition:
            continue
        name = part.get_param("name", header="content-disposition")
        filename = part.get_filename()
        payload = part.get_payload(decode=True) or b""
        if filename:
            files.setdefault(name or "file", []).append((filename, payload))  # type: ignore[arg-type]
        else:
            fields.setdefault(name or "field", []).append(payload.decode("utf-8", errors="replace"))
    return files, fields


def json_response(handler: BaseHTTPRequestHandler, status: int, payload: dict) -> None:
    data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
    handler.send_response(status)
    handler.send_header("Content-Type", "application/json; charset=utf-8")
    handler.send_header("Content-Length", str(len(data)))
    handler.end_headers()
    handler.wfile.write(data)


def file_response(handler: BaseHTTPRequestHandler, path: Path, download_name: str | None = None) -> None:
    if not path.exists() or not path.is_file():
        handler.send_error(HTTPStatus.NOT_FOUND)
        return
    content_type = mimetypes.guess_type(path.name)[0] or "application/octet-stream"
    data = path.read_bytes()
    handler.send_response(HTTPStatus.OK)
    handler.send_header("Content-Type", content_type)
    handler.send_header("Content-Length", str(len(data)))
    if download_name:
        ascii_fallback = "local_ocr_table.xlsx"
        encoded_name = quote(download_name.encode("utf-8"))
        handler.send_header("Content-Disposition", f"attachment; filename=\"{ascii_fallback}\"; filename*=UTF-8''{encoded_name}")
    handler.end_headers()
    handler.wfile.write(data)


def health_payload() -> dict:
    swift = shutil.which("swiftc") is not None
    tesseract = shutil.which("tesseract") is not None
    return {
        "ok": SCRIPT.exists(),
        "vision": swift,
        "tesseract": tesseract,
        "output_dir": str(EXPORT_ROOT),
    }


class Handler(BaseHTTPRequestHandler):
    server_version = "LocalOCRTable/1.0"

    def log_message(self, fmt: str, *args) -> None:
        sys.stderr.write("[%s] %s\n" % (self.log_date_time_string(), fmt % args))

    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        if parsed.path == "/":
            data = HTML.encode("utf-8")
            self.send_response(HTTPStatus.OK)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(data)))
            self.end_headers()
            self.wfile.write(data)
            return
        if parsed.path == "/api/health":
            json_response(self, 200, health_payload())
            return
        if parsed.path == "/download":
            query = parse_qs(parsed.query)
            file_id = query.get("file", [""])[0]
            if not re.fullmatch(r"[a-f0-9\-]+\.xlsx", file_id):
                self.send_error(HTTPStatus.BAD_REQUEST)
                return
            file_response(self, EXPORT_ROOT / file_id, "本地OCR表格整理.xlsx")
            return
        self.send_error(HTTPStatus.NOT_FOUND)

    def do_POST(self) -> None:
        parsed = urlparse(self.path)
        if parsed.path != "/api/process":
            self.send_error(HTTPStatus.NOT_FOUND)
            return
        try:
            files, fields = parse_multipart(self)
            uploads = files.get("images", [])
            if not uploads:
                raise ValueError("请先上传图片")
            engine = (fields.get("engine", ["auto"])[0] or "auto").strip()
            if engine not in {"auto", "vision", "tesseract"}:
                engine = "auto"

            job_id = uuid.uuid4().hex
            upload_dir = UPLOAD_ROOT / job_id
            upload_dir.mkdir(parents=True, exist_ok=True)
            EXPORT_ROOT.mkdir(parents=True, exist_ok=True)

            image_paths = []
            for filename, payload in uploads:  # type: ignore[misc]
                name = safe_name(filename)
                ext = Path(name).suffix.lower()
                if ext not in ALLOWED_EXTENSIONS:
                    raise ValueError(f"不支持的图片格式: {html.escape(name)}")
                path = upload_dir / name
                path.write_bytes(payload)
                image_paths.append(path)

            output_name = f"{job_id}.xlsx"
            output_path = EXPORT_ROOT / output_name

            # Run OCR processing in-process (avoids subprocess issues in PyInstaller)
            log_text = run_ocr(image_paths, output_path, engine)

            json_response(
                self,
                200,
                {
                    "ok": True,
                    "filename": "本地OCR表格整理.xlsx",
                    "download_url": f"/download?file={output_name}",
                    "output_path": str(output_path),
                    "log": log_text,
                },
            )
        except Exception as exc:
            json_response(self, 500, {"ok": False, "error": str(exc)})


def run_ocr(image_paths: list[Path], output_path: Path, engine: str) -> str:
    """Run OCR processing in-process to avoid subprocess issues in PyInstaller bundles."""
    sys.argv = [str(SCRIPT), *[str(p) for p in image_paths], "-o", str(output_path), "--engine", engine]
    stdout_buf = io.StringIO()
    stderr_buf = io.StringIO()
    try:
        os.environ.setdefault("LOCAL_OCR_RUNTIME_DIR", str(OUTPUT_ROOT / "runtime"))
        # Import the script module dynamically
        scripts_dir = str(ROOT / "scripts")
        if scripts_dir not in sys.path:
            sys.path.insert(0, scripts_dir)
        import local_ocr_to_excel
        with redirect_stdout(stdout_buf), redirect_stderr(stderr_buf):
            local_ocr_to_excel.main()
        return (stdout_buf.getvalue() + "\n" + stderr_buf.getvalue()).strip()
    except SystemExit:
        log_text = (stdout_buf.getvalue() + "\n" + stderr_buf.getvalue()).strip()
        return log_text
    except Exception as exc:
        log_text = (stdout_buf.getvalue() + "\n" + stderr_buf.getvalue()).strip()
        raise RuntimeError(log_text or f"OCR 处理失败: {exc}") from exc


def main() -> int:
    host = "127.0.0.1"
    port = 0  # Let OS assign a free port
    OUTPUT_ROOT.mkdir(parents=True, exist_ok=True)
    server = ThreadingHTTPServer((host, port), Handler)
    actual_port = server.server_address[1]
    url = f"http://{host}:{actual_port}"
    print(f"READY {actual_port}")
    # Write port file so the native wrapper can discover the URL
    port_file = Path(os.environ.get("LOCAL_OCR_PORT_FILE", OUTPUT_ROOT / ".server_port"))
    try:
        port_file.write_text(str(actual_port))
    except OSError:
        pass
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nStopped.")
    finally:
        try:
            port_file.unlink(missing_ok=True)
        except OSError:
            pass
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
