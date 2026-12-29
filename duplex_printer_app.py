import json
import os
import subprocess
import tempfile
import threading
import time
import urllib.parse
import webbrowser
import winsound
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

import pymupdf
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas

APP_DIR = os.path.dirname(os.path.abspath(__file__))
JOBS_DIR = os.path.join(APP_DIR, 'jobs')
TEST_DIR = os.path.join(APP_DIR, 'test_files')
STATUS_FILE = os.path.join(APP_DIR, 'print_status.json')
os.makedirs(JOBS_DIR, exist_ok=True)
os.makedirs(TEST_DIR, exist_ok=True)

PORT = 8765

# Global state for current print workflow
STATE = {
    'phase': 'IDLE',  # IDLE, PASS1_PRINTING, WAITING_FOR_FLIP, PASS2_PRINTING, SET_DONE, DONE, ERROR, ABORTED
    'printer': '',
    'batch_size': 10,         # Max pages per Windows print spool job (prevents HP 410 hang)
    'sheets_per_set': 20,     # Max physical sheets per flip-set (prevents HP 410 rear-tray double-feed)
    'cooldown_sec': 6,
    'dpi': 200,
    'pass1_reverse': True,    # HP Ink Tank 410 (driver reverses internally): Send Reverse [7,5,3,1] -> prints 1,3,5,7
    'pass2_reverse': True,    # Send Reverse [8,6,4,2] -> prints 2,4,6,8 -> turn finished stack over ONCE and Page 1 is on TOP!
    'pad_odd_files': True,
    'files': [],
    'total_sheets': 0,
    'merged_pdf': '',
    'sets': [],               # [{'set_num':1, 'sheet_start':1, 'sheet_end':20, 'pass1_pages':[...], 'pass2_pages':[...]}]
    'current_set_idx': 0,
    'current_chunk': 0,
    'total_chunks': 0,
    'current_page_progress': '',
    'logs': [],
    'abort_flag': False,
    'error': '',
}
STATE_LOCK = threading.RLock()


def log_msg(msg):
    ts = time.strftime('%H:%M:%S')
    line = f'[{ts}] {msg}'
    print(line, flush=True)
    with STATE_LOCK:
        STATE['logs'].append(line)
        STATE['logs'] = STATE['logs'][-150:]
    save_status()


def save_status():
    try:
        with STATE_LOCK:
            snap = {k: v for k, v in STATE.items() if k != 'sets'}
            snap['num_sets'] = len(STATE['sets'])
            snap['set_summary'] = [
                {
                    'set_num': s['set_num'],
                    'sheets': len(s['pass1_pages']),
                    'page_range': f"{s['page_start']}–{s['page_end']}"
                } for s in STATE['sets']
            ]
        with open(STATUS_FILE, 'w', encoding='utf-8') as f:
            json.dump(snap, f, indent=2)
    except Exception:
        pass


def get_windows_printers():
    ps = "Get-Printer | Select-Object Name, PrinterStatus | ConvertTo-Json -Compress"
    try:
        out = subprocess.check_output(
            ['powershell', '-NoProfile', '-Command', ps],
            stderr=subprocess.DEVNULL, text=True, timeout=10
        ).strip()
        if not out:
            return []
        data = json.loads(out)
        if isinstance(data, dict):
            data = [data]
        return [p['Name'] for p in data if p.get('Name')]
    except Exception as e:
        log_msg(f'Could not list printers: {e}')
        return []


def wait_for_printer_idle(printer_name, timeout_sec=20):
    # Remote Desktop redirected printers often hang Get-PrintJob; use clean short check/cooldown instead
    if 'redirected' in printer_name.lower():
        time.sleep(3)
        return
    ps = (
        f"$p = '{printer_name.replace(chr(39), chr(39)*2)}'; "
        f"$jobs = Get-PrintJob -PrinterName $p -ErrorAction SilentlyContinue; "
        f"if ($jobs) {{ ($jobs | Measure-Object).Count }} else {{ 0 }}"
    )
    start = time.time()
    while time.time() - start < timeout_sec:
        with STATE_LOCK:
            if STATE['abort_flag']:
                return
        try:
            out = subprocess.check_output(
                ['powershell', '-NoProfile', '-Command', ps],
                stderr=subprocess.DEVNULL, text=True, timeout=5
            ).strip()
            if out == '0' or out == '':
                return
        except Exception:
            return
        time.sleep(2)


def trigger_flip_alert(set_num, total_sets, set_sheets, printer_name):
    try:
        for freq, dur in [(880, 220), (1175, 220), (1568, 400), (1568, 400)]:
            winsound.Beep(freq, dur)
            time.sleep(0.08)
    except Exception:
        pass

    ps_alert = (
        "Add-Type -AssemblyName PresentationFramework; "
        f"[System.Windows.MessageBox]::Show("
        f"'SET {set_num}/{total_sets} — PASS 1 COMPLETE! ({set_sheets} sheets printed on {printer_name}).`n`n"
        f"1. Let ink dry 1–2 min & gently FAN the edges (prevents double-feed).`n"
        f"2. Flip the ENTIRE {set_sheets}-sheet stack back into the rear tray.`n"
        f"3. Reply FLIPPED in Antigravity (or click Continue Pass 2 at localhost:{PORT}).', "
        f"'DUPLEX PRINTER — FLIP SET {set_num}/{total_sets} NOW', 'OK', 'Information')"
    )
    subprocess.Popen(['powershell', '-NoProfile', '-WindowStyle', 'Hidden', '-Command', ps_alert])


def print_pdf_chunk_to_printer(pdf_path, printer_name, dpi=200):
    tmp_dir = tempfile.mkdtemp(prefix='duplex_chunk_')
    img_paths = []
    doc = pymupdf.open(pdf_path)
    try:
        for i, page in enumerate(doc):
            pix = page.get_pixmap(dpi=dpi, alpha=False)
            img_file = os.path.join(tmp_dir, f'pg_{i:04d}.png')
            pix.save(img_file)
            img_paths.append(img_file)
    finally:
        doc.close()

    manifest = os.path.join(tmp_dir, 'pages.txt')
    with open(manifest, 'w', encoding='utf-8') as f:
        for p in img_paths:
            f.write(p + '\n')

    ps_script = os.path.join(tmp_dir, 'print_chunk.ps1')
    escaped_printer = printer_name.replace("'", "''")
    escaped_manifest = manifest.replace("'", "''")
    ps_code = f"""
Add-Type -AssemblyName System.Drawing
$files = Get-Content -Path '{escaped_manifest}' -Encoding UTF8
$script:idx = 0
$pd = New-Object System.Drawing.Printing.PrintDocument
$pd.PrinterSettings.PrinterName = '{escaped_printer}'
$pd.DocumentName = 'DuplexBatch_{os.path.basename(pdf_path)}'
$pd.DefaultPageSettings.Margins = New-Object System.Drawing.Printing.Margins(0, 0, 0, 0)
$pd.add_PrintPage({{
    param($sender, $e)
    $imgPath = $files[$script:idx]
    $img = [System.Drawing.Image]::FromFile($imgPath)
    try {{
        $bounds = $e.PageBounds
        $ratioX = $bounds.Width / $img.Width
        $ratioY = $bounds.Height / $img.Height
        $ratio = [Math]::Min($ratioX, $ratioY)
        $newW = [int]($img.Width * $ratio)
        $newH = [int]($img.Height * $ratio)
        $posX = [int](($bounds.Width - $newW) / 2)
        $posY = [int](($bounds.Height - $newH) / 2)
        $e.Graphics.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
        $e.Graphics.DrawImage($img, $posX, $posY, $newW, $newH)
    }} finally {{
        $img.Dispose()
    }}
    $script:idx++
    $e.HasMorePages = ($script:idx -lt $files.Count)
}})
$pd.Print()
$pd.Dispose()
"""
    with open(ps_script, 'w', encoding='utf-8') as f:
        f.write(ps_code)

    try:
        res = subprocess.run(
            ['powershell', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', ps_script],
            capture_output=True, text=True, timeout=300
        )
        if res.returncode != 0:
            raise RuntimeError(res.stderr.strip() or res.stdout.strip() or 'PrintDocument failed')
    finally:
        for p in img_paths:
            try:
                os.remove(p)
            except Exception:
                pass
        for p in (manifest, ps_script):
            try:
                os.remove(p)
            except Exception:
                pass
        try:
            os.rmdir(tmp_dir)
        except Exception:
            pass


def generate_test_mode_pdfs():
    specs = [
        ('Test_File_A_3pages.pdf', 'TEST FILE A (3 Pages + 1 Auto-Blank Back)', [
            ('FILE A — PAGE 1 of 3', 'SHEET 1 — FRONT (ODD)', 'Back of this sheet MUST say: FILE A — PAGE 2 of 3'),
            ('FILE A — PAGE 2 of 3', 'SHEET 1 — BACK (EVEN)', 'Front of this sheet MUST say: FILE A — PAGE 1 of 3'),
            ('FILE A — PAGE 3 of 3', 'SHEET 2 — FRONT (ODD)', 'Back of this sheet MUST be BLANK (auto-pad before File B)'),
        ]),
        ('Test_File_B_2pages.pdf', 'TEST FILE B (2 Pages)', [
            ('FILE B — PAGE 1 of 2', 'SHEET 3 — FRONT (ODD)', 'Back of this sheet MUST say: FILE B — PAGE 2 of 2'),
            ('FILE B — PAGE 2 of 2', 'SHEET 3 — BACK (EVEN)', 'Front of this sheet MUST say: FILE B — PAGE 1 of 2'),
        ]),
        ('Test_File_C_2pages.pdf', 'TEST FILE C (2 Pages)', [
            ('FILE C — PAGE 1 of 2', 'SHEET 4 — FRONT (ODD)', 'Back of this sheet MUST say: FILE C — PAGE 2 of 2'),
            ('FILE C — PAGE 2 of 2', 'SHEET 4 — BACK (EVEN)', 'Front of this sheet MUST say: FILE C — PAGE 1 of 2'),
        ]),
    ]

    created = []
    w, h = A4
    for filename, subtitle, pages in specs:
        path = os.path.join(TEST_DIR, filename)
        c = canvas.Canvas(path, pagesize=A4)
        for main_title, side_label, check_note in pages:
            is_front = 'FRONT' in side_label
            accent = colors.HexColor('#0d47a1') if is_front else colors.HexColor('#008940')

            c.setStrokeColor(accent)
            c.setLineWidth(4)
            c.rect(36, 36, w - 72, h - 72)

            c.setFillColor(accent)
            c.setFont('Helvetica-Bold', 22)
            c.drawCentredString(w / 2, h - 85, '^^^   TOP EDGE OF PAGE   ^^^')

            c.setFillColor(accent)
            c.rect(80, h - 180, w - 160, 56, fill=1, stroke=0)
            c.setFillColor(colors.white)
            c.setFont('Helvetica-Bold', 24)
            c.drawCentredString(w / 2, h - 160, side_label)

            c.setFillColor(colors.HexColor('#0f172a'))
            c.setFont('Helvetica-Bold', 34)
            c.drawCentredString(w / 2, h / 2 + 55, main_title)

            c.setFont('Helvetica', 16)
            c.setFillColor(colors.HexColor('#475569'))
            c.drawCentredString(w / 2, h / 2 + 15, subtitle)

            c.setFillColor(colors.HexColor('#f1f5f9'))
            c.setStrokeColor(colors.HexColor('#94a3b8'))
            c.setLineWidth(1.5)
            c.rect(70, h / 2 - 120, w - 140, 90, fill=1, stroke=1)
            c.setFillColor(colors.HexColor('#b91c1c'))
            c.setFont('Helvetica-Bold', 14)
            c.drawCentredString(w / 2, h / 2 - 62, 'DUPLEX ALIGNMENT CHECK:')
            c.setFillColor(colors.HexColor('#0f172a'))
            c.setFont('Helvetica-Bold', 15)
            c.drawCentredString(w / 2, h / 2 - 92, check_note)

            c.setFont('Helvetica', 12)
            c.setFillColor(colors.HexColor('#64748b'))
            c.drawCentredString(w / 2, 70, 'Skoder Manual Duplex Batch Printer — 8-Page (4 Physical Sheets) Verification Test')
            c.showPage()
        c.save()
        created.append({'path': path, 'name': filename, 'pages': len(pages), 'copies': 1})
    return created


def prepare_flip_sets_plan(files, pad_odd_files, pass1_reverse, pass2_reverse, sheets_per_set):
    """
    Merges all queued files into one logical PDF (padding odd-page files with 1 blank back page)
    and slices into safe Flip-Sets of max `sheets_per_set` physical sheets (= 2 * sheets_per_set logical pages).
    """
    merged_path = os.path.join(JOBS_DIR, 'current_batch_merged.pdf')
    out_doc = pymupdf.open()

    for f in files:
        copies = max(1, int(f.get('copies', 1)))
        for _ in range(copies):
            src = pymupdf.open(f['path'])
            n = len(src)
            out_doc.insert_pdf(src)
            src.close()
            if pad_odd_files and (n % 2 == 1):
                out_doc.new_page(width=595, height=842)

    if len(out_doc) % 2 == 1:
        out_doc.new_page(width=595, height=842)

    total_pages = len(out_doc)
    out_doc.save(merged_path, garbage=3, deflate=True)
    out_doc.close()

    pages_per_set = max(2, int(sheets_per_set) * 2)
    sets = []
    set_num = 1
    for start in range(0, total_pages, pages_per_set):
        end = min(start + pages_per_set, total_pages)  # exclusive, always even
        odd_idx = list(range(start, end, 2))
        even_idx = list(range(start + 1, end, 2))
        if pass1_reverse:
            odd_idx.reverse()
        if pass2_reverse:
            even_idx.reverse()
        sets.append({
            'set_num': set_num,
            'page_start': start + 1,
            'page_end': end,
            'pass1_pages': odd_idx,
            'pass2_pages': even_idx,
        })
        set_num += 1

    return merged_path, total_pages, sets


def run_pass_worker(pass_num, override_page_indices=None):
    try:
        with STATE_LOCK:
            printer = STATE['printer']
            batch_size = max(1, int(STATE['batch_size']))
            cooldown = max(0, int(STATE['cooldown_sec']))
            dpi = int(STATE['dpi'])
            merged_pdf = STATE['merged_pdf']
            s_idx = STATE['current_set_idx']
            total_sets = len(STATE['sets'])
            cur_set = STATE['sets'][s_idx]
            set_num = cur_set['set_num']
            if override_page_indices is not None:
                page_indices = list(override_page_indices)
            else:
                page_indices = list(cur_set['pass1_pages'] if pass_num == 1 else cur_set['pass2_pages'])
            STATE['abort_flag'] = False
            STATE['error'] = ''
            STATE['phase'] = 'PASS1_PRINTING' if pass_num == 1 else 'PASS2_PRINTING'

        chunks = [page_indices[i:i + batch_size] for i in range(0, len(page_indices), batch_size)]
        with STATE_LOCK:
            STATE['total_chunks'] = len(chunks)
            STATE['current_chunk'] = 0

        label = f'SET {set_num}/{total_sets} PASS {pass_num} ({"ODD/FRONTS" if pass_num == 1 else "EVEN/BACKS"})'
        log_msg(f'Starting {label}: {len(page_indices)} pages in {len(chunks)} safe batch(es) of max {batch_size} -> "{printer}"')

        src = pymupdf.open(merged_pdf)
        try:
            for idx, chunk in enumerate(chunks, start=1):
                with STATE_LOCK:
                    if STATE['abort_flag']:
                        STATE['phase'] = 'ABORTED'
                        log_msg(f'{label} ABORTED by user.')
                        return
                    STATE['current_chunk'] = idx
                    human_pages = [p + 1 for p in chunk]
                    STATE['current_page_progress'] = f'{label} — Batch {idx}/{len(chunks)} (pages {human_pages})'

                chunk_pdf = os.path.join(JOBS_DIR, f'set{set_num}_pass{pass_num}_chunk_{idx:03d}.pdf')
                cdoc = pymupdf.open()
                for pno in chunk:
                    cdoc.insert_pdf(src, from_page=pno, to_page=pno)
                cdoc.save(chunk_pdf)
                cdoc.close()

                log_msg(f'{label} — Sending Batch {idx}/{len(chunks)} ({len(chunk)} pages: {human_pages})...')
                print_pdf_chunk_to_printer(chunk_pdf, printer, dpi=dpi)
                log_msg(f'{label} — Batch {idx}/{len(chunks)} spooled. Waiting for printer idle...')
                wait_for_printer_idle(printer, timeout_sec=120)

                if idx < len(chunks) and cooldown > 0:
                    log_msg(f'Cooling down {cooldown}s before next batch...')
                    for _ in range(cooldown):
                        with STATE_LOCK:
                            if STATE['abort_flag']:
                                STATE['phase'] = 'ABORTED'
                                log_msg('Aborted during cooldown.')
                                return
                        time.sleep(1)
        finally:
            src.close()

        if pass_num == 1:
            set_sheets = len(cur_set['pass1_pages'])
            with STATE_LOCK:
                STATE['phase'] = 'WAITING_FOR_FLIP'
                STATE['current_page_progress'] = (
                    f'SET {set_num}/{total_sets} PASS 1 COMPLETE ({set_sheets} sheets)! '
                    f'Let dry 1–2 min, fan edges, flip stack, and click Continue Pass 2 (or reply "flipped" in Antigravity).'
                )
            log_msg(f'SET {set_num}/{total_sets} PASS 1 COMPLETE ({set_sheets} sheets)! Alerting user to flip.')
            trigger_flip_alert(set_num, total_sets, set_sheets, printer)
        else:
            with STATE_LOCK:
                if s_idx + 1 < total_sets:
                    STATE['current_set_idx'] = s_idx + 1
                    next_set = STATE['sets'][s_idx + 1]
                    STATE['phase'] = 'SET_DONE'
                    STATE['current_page_progress'] = (
                        f'SET {set_num}/{total_sets} COMPLETE! Remove printed stack. '
                        f'Ready for SET {next_set["set_num"]}/{total_sets} ({len(next_set["pass1_pages"])} sheets, pages {next_set["page_start"]}–{next_set["page_end"]}).'
                    )
                    log_msg(f'SET {set_num}/{total_sets} COMPLETE! Ready for next set.')
                else:
                    STATE['phase'] = 'DONE'
                    STATE['current_page_progress'] = f'ALL {total_sets} SET(S) COMPLETE! Both sides printed cleanly.'
                    log_msg(f'ALL {total_sets} SET(S) COMPLETE! Double-sided batch printing finished.')
            try:
                winsound.Beep(1046, 200)
                winsound.Beep(1318, 200)
                winsound.Beep(1568, 450)
            except Exception:
                pass
    except Exception as e:
        with STATE_LOCK:
            STATE['phase'] = 'ERROR'
            STATE['error'] = str(e)
        log_msg(f'ERROR during Pass {pass_num}: {e}')


HTML_PAGE = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<title>Skoder Manual Duplex Batch Printer</title>
<style>
  :root { --bg:#0f172a; --card:#1e293b; --border:#334155; --text:#f1f5f9; --muted:#94a3b8; --blue:#3b82f6; --green:#22c55e; --amber:#f59e0b; --red:#ef4444; }
  * { box-sizing:border-box; font-family: 'Segoe UI', system-ui, sans-serif; }
  body { margin:0; background:var(--bg); color:var(--text); padding:20px; }
  .wrap { max-width:1080px; margin:0 auto; }
  h1 { margin:0 0 4px; font-size:22px; display:flex; align-items:center; gap:10px; }
  .sub { color:var(--muted); font-size:13px; margin-bottom:18px; }
  .grid { display:grid; grid-template-columns: 1.35fr 1fr; gap:16px; }
  .card { background:var(--card); border:1px solid var(--border); border-radius:10px; padding:16px; margin-bottom:16px; }
  .card h2 { margin:0 0 12px; font-size:15px; color:#93c5fd; text-transform:uppercase; letter-spacing:.5px; }
  label { display:block; font-size:12px; color:var(--muted); margin-bottom:4px; }
  select, input[type=number], input[type=text] { width:100%; background:#0f172a; color:var(--text); border:1px solid var(--border); border-radius:6px; padding:8px 10px; font-size:13px; }
  .row2 { display:grid; grid-template-columns:1fr 1fr; gap:10px; margin-bottom:10px; }
  button { cursor:pointer; border:none; border-radius:6px; padding:9px 14px; font-weight:600; font-size:13px; transition:.15s; }
  .btn-blue { background:var(--blue); color:#fff; } .btn-blue:hover { background:#2563eb; }
  .btn-green { background:var(--green); color:#052e16; } .btn-green:hover { background:#16a34a; color:#fff; }
  .btn-amber { background:var(--amber); color:#451a03; } .btn-amber:hover { background:#d97706; color:#fff; }
  .btn-red { background:var(--red); color:#fff; } .btn-red:hover { background:#dc2626; }
  .btn-ghost { background:#334155; color:#e2e8f0; } .btn-ghost:hover { background:#475569; }
  .btn-row { display:flex; flex-wrap:wrap; gap:8px; margin-top:10px; }
  table { width:100%; border-collapse:collapse; font-size:12.5px; margin-top:8px; }
  th, td { padding:7px 8px; border-bottom:1px solid var(--border); text-align:left; }
  th { color:var(--muted); font-weight:600; }
  .chk { display:flex; align-items:center; gap:8px; font-size:13px; margin:6px 0; cursor:pointer; }
  .chk input { width:auto; }
  .banner { padding:14px 16px; border-radius:8px; margin-bottom:16px; font-weight:600; display:none; }
  .banner.flip { background:#451a03; border:2px solid var(--amber); color:#fef3c7; animation: pulse 1.4s infinite; }
  .banner.setdone { background:#172554; border:2px solid var(--blue); color:#dbeafe; }
  .banner.done { background:#052e16; border:2px solid var(--green); color:#dcfce7; }
  .banner.err { background:#450a0a; border:2px solid var(--red); color:#fee2e2; }
  @keyframes pulse { 0%,100% { box-shadow:0 0 0 0 rgba(245,158,11,.5); } 50% { box-shadow:0 0 0 10px rgba(245,158,11,0); } }
  .logbox { background:#020617; border:1px solid var(--border); border-radius:6px; padding:10px; height:210px; overflow-y:auto; font-family:Consolas, monospace; font-size:12px; color:#a7f3d0; white-space:pre-wrap; }
  .pill { display:inline-block; padding:3px 9px; border-radius:99px; font-size:11px; font-weight:700; background:#1e3a8a; color:#bfdbfe; }
  .stats { display:grid; grid-template-columns:repeat(3,1fr); gap:8px; margin-bottom:12px; }
  .stat { background:#0f172a; border:1px solid var(--border); border-radius:8px; padding:10px; text-align:center; }
  .stat b { font-size:20px; display:block; color:#38bdf8; }
  .stat span { font-size:11px; color:var(--muted); }
</style>
</head>
<body>
<div class="wrap">
  <h1>🖨️ Manual Duplex Batch Printer <span id="phasePill" class="pill">IDLE</span></h1>
  <div class="sub">HP Ink Tank 410 Verified (Both Passes Reverse) • 20-Sheet Safe Flip-Sets (Anti-Double-Feed) • 10-Page Spool Chunks</div>

  <div id="flipBanner" class="banner flip">
    <div id="flipMsg">⚠️ PASS 1 COMPLETE! Let ink dry 1–2 min, fan edges, flip the stack, then click Continue Pass 2.</div>
    <div style="margin-top:10px;">
      <button class="btn-green" onclick="startPass2()">▶ CONTINUE → PRINT PASS 2 (EVEN PAGES)</button>
      <button class="btn-red" onclick="abortJob()">Abort</button>
    </div>
  </div>
  <div id="setDoneBanner" class="banner setdone">
    <div id="setDoneMsg">✅ Flip-Set Complete! Remove finished stack and start next set.</div>
    <div style="margin-top:10px;">
      <button class="btn-blue" onclick="startNextSet()">▶ START NEXT FLIP-SET (PASS 1)</button>
    </div>
  </div>
  <div id="doneBanner" class="banner done">✅ ALL DONE! Every flip-set printed cleanly on both sides.</div>
  <div id="errBanner" class="banner err"></div>

  <div class="grid">
    <div>
      <div class="card">
        <h2>1. Batch PDF Queue</h2>
        <div class="btn-row" style="margin-top:0; margin-bottom:10px;">
          <button class="btn-amber" onclick="loadTestMode()">🧪 8-Page (4 Sheets) Test</button>
          <button class="btn-blue" onclick="loadPremierCopy(1)">📂 Preset Copy 1</button>
          <button class="btn-blue" onclick="loadPremierCopy(2)">📂 Preset Copy 2</button>
          <button class="btn-ghost" onclick="clearQueue()">Clear</button>
        </div>
        <div style="display:flex; gap:8px;">
          <input type="text" id="filePathInput" placeholder="Paste full local PDF path and click Add">
          <button class="btn-ghost" onclick="addFileByPath()">+ Add</button>
        </div>
        <div style="margin-top:8px;">
          <input type="file" id="fileUpload" accept=".pdf" multiple onchange="uploadFiles(this.files)">
        </div>
        <table>
          <thead><tr><th>#</th><th>File Name</th><th>Pages</th><th>Copies</th><th></th></tr></thead>
          <tbody id="queueBody"><tr><td colspan="5" style="color:var(--muted);text-align:center;">No files queued yet</td></tr></tbody>
        </table>
      </div>

      <div class="card">
        <h2>3. Live Activity &amp; Spooler Log</h2>
        <div id="progressText" style="font-size:13px; color:#fde68a; margin-bottom:8px;">Ready.</div>
        <div id="logBox" class="logbox"></div>
      </div>
    </div>

    <div>
      <div class="card">
        <h2>2. Printer &amp; Anti-Double-Feed Settings</h2>
        <div class="stats">
          <div class="stat"><b id="statPages">0</b><span>Logical Pages</span></div>
          <div class="stat"><b id="statSheets">0</b><span>Physical Sheets</span></div>
          <div class="stat"><b id="statSets">0</b><span>Flip-Sets</span></div>
        </div>

        <label>Target Windows Printer</label>
        <div style="display:flex; gap:6px; margin-bottom:10px;">
          <select id="printerSelect"></select>
          <button class="btn-ghost" onclick="refreshPrinters()">↻</button>
        </div>

        <div class="row2">
          <div><label>Sheets / Flip-Set (Anti-Double-Feed)</label><input type="number" id="sheetsPerSet" value="20" min="2" max="100" onchange="poll()"></div>
          <div><label>Max Pages / Spool Batch</label><input type="number" id="batchSize" value="10" min="1" max="50"></div>
        </div>
        <div class="row2">
          <div><label>Cooldown Between Batches (sec)</label><input type="number" id="cooldownSec" value="6" min="0" max="60"></div>
          <div><label>Print DPI</label><select id="dpiSelect"><option value="150">150 (Fast)</option><option value="200" selected>200 (Balanced)</option><option value="300">300 (Crisp)</option></select></div>
        </div>

        <label>Paper-Stack Flip Order Preset</label>
        <select id="orderPreset" onchange="applyPreset()" style="margin-bottom:8px;">
          <option value="both_rev" selected>HP Ink Tank 410 (Verified Book-Order): Pass 1 Reverse → Pass 2 Reverse</option>
          <option value="both_fwd">Pass 1 Forward → Pass 2 Forward</option>
          <option value="hp_faceup">Pass 1 Reverse → Pass 2 Forward</option>
          <option value="laser_facedown">Standard Face-Down Laser: Pass 1 Forward → Pass 2 Reverse</option>
        </select>

        <label class="chk"><input type="checkbox" id="pass1Rev" checked> Pass 1 (Odd pages): Reverse (Last Page First)</label>
        <label class="chk"><input type="checkbox" id="pass2Rev" checked> Pass 2 (Even pages): Reverse (Last Page First)</label>
        <label class="chk"><input type="checkbox" id="padOdd" checked> Auto-pad odd-page files with 1 blank back</label>

        <div class="btn-row" style="margin-top:14px;">
          <button class="btn-blue" style="flex:1; padding:12px;" onclick="startPass1()">🚀 START SET 1 — PASS 1</button>
          <button class="btn-red" onclick="abortJob()">⏹ Abort</button>
        </div>
      </div>
    </div>
  </div>
</div>

<script>
async function api(url, opts={}) { return await (await fetch(url, opts)).json(); }
function applyPreset() {
  const v = document.getElementById('orderPreset').value;
  document.getElementById('pass1Rev').checked = (v === 'hp_faceup' || v === 'both_rev');
  document.getElementById('pass2Rev').checked = (v === 'laser_facedown' || v === 'both_rev');
}
async function refreshPrinters() {
  const d = await api('/api/printers');
  const sel = document.getElementById('printerSelect');
  sel.innerHTML = '';
  let chosen = 0;
  d.printers.forEach((p, i) => {
    const o = document.createElement('option');
    o.value = p; o.textContent = p;
    if (p.toLowerCase().includes('hp') || p.toLowerCase().includes('ink')) chosen = i;
    sel.appendChild(o);
  });
  if (d.printers.length) sel.selectedIndex = chosen;
}
async function loadTestMode() { await api('/api/load_test', {method:'POST'}); poll(); }
async function loadPremierCopy(n) { await api('/api/load_premier_copy?copy=' + n, {method:'POST'}); poll(); }
async function clearQueue() { await api('/api/clear', {method:'POST'}); poll(); }
async function addFileByPath() {
  const p = document.getElementById('filePathInput').value.trim();
  if (!p) return;
  const r = await api('/api/add_path', {method:'POST', headers:{'Content-Type':'application/json'}, body:JSON.stringify({path:p})});
  if (r.error) alert(r.error); else document.getElementById('filePathInput').value = '';
  poll();
}
async function uploadFiles(fileList) {
  for (const f of fileList) {
    await fetch('/api/upload?name=' + encodeURIComponent(f.name), {method:'POST', body: await f.arrayBuffer()});
  }
  document.getElementById('fileUpload').value = '';
  poll();
}
async function removeFile(idx) { await api('/api/remove', {method:'POST', headers:{'Content-Type':'application/json'}, body:JSON.stringify({index:idx})}); poll(); }
async function updateCopies(idx, val) { await api('/api/copies', {method:'POST', headers:{'Content-Type':'application/json'}, body:JSON.stringify({index:idx, copies:parseInt(val)||1})}); poll(); }
async function startPass1() {
  const payload = {
    printer: document.getElementById('printerSelect').value,
    batch_size: parseInt(document.getElementById('batchSize').value) || 10,
    sheets_per_set: parseInt(document.getElementById('sheetsPerSet').value) || 20,
    cooldown_sec: parseInt(document.getElementById('cooldownSec').value) || 6,
    dpi: parseInt(document.getElementById('dpiSelect').value) || 200,
    pass1_reverse: document.getElementById('pass1Rev').checked,
    pass2_reverse: document.getElementById('pass2Rev').checked,
    pad_odd_files: document.getElementById('padOdd').checked
  };
  const r = await api('/api/start_pass1', {method:'POST', headers:{'Content-Type':'application/json'}, body:JSON.stringify(payload)});
  if (r.error) alert(r.error);
  poll();
}
async function startPass2() { const r = await api('/api/start_pass2', {method:'POST'}); if (r.error) alert(r.error); poll(); }
async function startNextSet() { const r = await api('/api/start_next_set', {method:'POST'}); if (r.error) alert(r.error); poll(); }
async function abortJob() { await api('/api/abort', {method:'POST'}); poll(); }

async function poll() {
  const s = await api('/api/status');
  document.getElementById('phasePill').textContent = s.phase;
  document.getElementById('progressText').textContent = s.current_page_progress || 'Ready.';
  document.getElementById('logBox').textContent = (s.logs || []).join('\n');
  document.getElementById('logBox').scrollTop = document.getElementById('logBox').scrollHeight;

  document.getElementById('flipBanner').style.display = (s.phase === 'WAITING_FOR_FLIP') ? 'block' : 'none';
  document.getElementById('flipMsg').textContent = s.current_page_progress || '';
  document.getElementById('setDoneBanner').style.display = (s.phase === 'SET_DONE') ? 'block' : 'none';
  document.getElementById('setDoneMsg').textContent = s.current_page_progress || '';
  document.getElementById('doneBanner').style.display = (s.phase === 'DONE') ? 'block' : 'none';
  const errB = document.getElementById('errBanner');
  if (s.phase === 'ERROR') { errB.style.display = 'block'; errB.textContent = '❌ ERROR: ' + s.error; }
  else errB.style.display = 'none';

  const pad = document.getElementById('padOdd').checked;
  const sps = parseInt(document.getElementById('sheetsPerSet').value) || 20;
  let totalLog = 0;
  const tb = document.getElementById('queueBody');
  if (!s.files || !s.files.length) {
    tb.innerHTML = '<tr><td colspan="5" style="color:var(--muted);text-align:center;">No files queued yet</td></tr>';
  } else {
    tb.innerHTML = s.files.map((f, i) => {
      const p = f.pages + ((pad && f.pages % 2 === 1) ? 1 : 0);
      totalLog += p * (f.copies || 1);
      return `<tr>
        <td>${i+1}</td>
        <td title="${f.path}">${f.name}</td>
        <td>${f.pages}${pad && f.pages%2===1 ? ' <span style="color:#fbbf24">(+1 pad)</span>' : ''}</td>
        <td><input type="number" min="1" max="10" value="${f.copies||1}" style="width:55px;padding:3px 6px;" onchange="updateCopies(${i}, this.value)"></td>
        <td><button class="btn-ghost" style="padding:3px 8px;" onclick="removeFile(${i})">✕</button></td>
      </tr>`;
    }).join('');
  }
  const sheets = Math.ceil(totalLog / 2);
  document.getElementById('statPages').textContent = totalLog;
  document.getElementById('statSheets').textContent = sheets;
  document.getElementById('statSets').textContent = sheets ? Math.ceil(sheets / sps) : 0;
}

refreshPrinters();
poll();
setInterval(poll, 2000);
</script>
</body>
</html>
"""


class Handler(BaseHTTPRequestHandler):
    def log_message(self, format, *args):
        pass

    def _send_json(self, obj, code=200):
        b = json.dumps(obj).encode('utf-8')
        self.send_response(code)
        self.send_header('Content-Type', 'application/json')
        self.send_header('Content-Length', str(len(b)))
        self.end_headers()
        self.wfile.write(b)

    def _read_json(self):
        ln = int(self.headers.get('Content-Length', 0))
        return json.loads(self.rfile.read(ln).decode('utf-8')) if ln else {}

    def do_GET(self):
        if self.path == '/' or self.path.startswith('/?'):
            b = HTML_PAGE.encode('utf-8')
            self.send_response(200)
            self.send_header('Content-Type', 'text/html; charset=utf-8')
            self.send_header('Content-Length', str(len(b)))
            self.end_headers()
            self.wfile.write(b)
        elif self.path == '/api/printers':
            self._send_json({'printers': get_windows_printers()})
        elif self.path == '/api/status':
            with STATE_LOCK:
                snap = {k: v for k, v in STATE.items() if k != 'sets'}
                snap['num_sets'] = len(STATE['sets'])
                snap['set_summary'] = [
                    {
                        'set_num': s['set_num'],
                        'sheets': len(s['pass1_pages']),
                        'page_range': f"{s['page_start']}–{s['page_end']}"
                    } for s in STATE['sets']
                ]
            self._send_json(snap)
        else:
            self.send_error(404)

    def do_POST(self):
        parsed = urllib.parse.urlparse(self.path)
        if parsed.path == '/api/load_test':
            test_files = generate_test_mode_pdfs()
            with STATE_LOCK:
                STATE['files'] = test_files
                STATE['phase'] = 'IDLE'
                STATE['current_page_progress'] = 'Loaded 8-Page (4 Sheets) Test Mode (HP 410 Both-Passes-Reverse verified). Ready!'
            log_msg('Loaded 8-Page (4 Sheets) Test Mode.')
            self._send_json({'ok': True})

        elif parsed.path == '/api/load_premier_copy':
            qs = urllib.parse.parse_qs(parsed.query)
            copy_num = qs.get('copy', ['1'])[0]
            presets_file = os.path.join(APP_DIR, 'presets.local.json')
            if not os.path.exists(presets_file):
                self._send_json({'error': 'No presets.local.json configured. Add PDFs manually or create presets.local.json.'}, 400)
                return
            with open(presets_file, 'r', encoding='utf-8') as f:
                presets = json.load(f)
            paths = presets.get(f'copy_{copy_num}', [])
            loaded = []
            for p in paths:
                if os.path.exists(p):
                    d = pymupdf.open(p)
                    loaded.append({'path': p, 'name': os.path.basename(p), 'pages': len(d), 'copies': 1})
                    d.close()
            with STATE_LOCK:
                STATE['files'] = loaded
                STATE['phase'] = 'IDLE'
                STATE['current_page_progress'] = f'Loaded Local Preset Copy {copy_num} ({len(loaded)} file(s)).'
            log_msg(f'Loaded local preset copy_{copy_num} ({len(loaded)} file(s)).')
            self._send_json({'ok': True})

        elif parsed.path == '/api/clear':
            with STATE_LOCK:
                STATE['files'] = []
                STATE['phase'] = 'IDLE'
            self._send_json({'ok': True})

        elif parsed.path == '/api/add_path':
            p = self._read_json().get('path', '').strip().strip('"')
            if not os.path.exists(p):
                self._send_json({'error': f'File not found: {p}'}, 400)
                return
            d = pymupdf.open(p)
            n = len(d)
            d.close()
            with STATE_LOCK:
                STATE['files'].append({'path': p, 'name': os.path.basename(p), 'pages': n, 'copies': 1})
            self._send_json({'ok': True})

        elif parsed.path == '/api/upload':
            qs = urllib.parse.parse_qs(parsed.query)
            fname = os.path.basename(qs.get('name', ['uploaded.pdf'])[0])
            ln = int(self.headers.get('Content-Length', 0))
            dest = os.path.join(JOBS_DIR, f'upload_{int(time.time())}_{fname}')
            with open(dest, 'wb') as f:
                f.write(self.rfile.read(ln))
            d = pymupdf.open(dest)
            n = len(d)
            d.close()
            with STATE_LOCK:
                STATE['files'].append({'path': dest, 'name': fname, 'pages': n, 'copies': 1})
            self._send_json({'ok': True})

        elif parsed.path == '/api/remove':
            idx = int(self._read_json().get('index', -1))
            with STATE_LOCK:
                if 0 <= idx < len(STATE['files']):
                    STATE['files'].pop(idx)
            self._send_json({'ok': True})

        elif parsed.path == '/api/copies':
            body = self._read_json()
            idx = int(body.get('index', -1))
            cp = max(1, int(body.get('copies', 1)))
            with STATE_LOCK:
                if 0 <= idx < len(STATE['files']):
                    STATE['files'][idx]['copies'] = cp
            self._send_json({'ok': True})

        elif parsed.path == '/api/start_pass1':
            body = self._read_json()
            with STATE_LOCK:
                if STATE['phase'] in ('PASS1_PRINTING', 'PASS2_PRINTING'):
                    self._send_json({'error': 'A print pass is already running.'}, 400)
                    return
                if not STATE['files']:
                    self._send_json({'error': 'Please add PDFs or load Test Mode first.'}, 400)
                    return
                if not body.get('printer'):
                    self._send_json({'error': 'Please select a target Windows printer.'}, 400)
                    return
                STATE['printer'] = body['printer']
                STATE['batch_size'] = int(body.get('batch_size', 10))
                STATE['sheets_per_set'] = int(body.get('sheets_per_set', 20))
                STATE['cooldown_sec'] = int(body.get('cooldown_sec', 6))
                STATE['dpi'] = int(body.get('dpi', 200))
                STATE['pass1_reverse'] = bool(body.get('pass1_reverse', True))
                STATE['pass2_reverse'] = bool(body.get('pass2_reverse', True))
                STATE['pad_odd_files'] = bool(body.get('pad_odd_files', True))
                files_copy = list(STATE['files'])

            merged_pdf, total_pages, sets = prepare_flip_sets_plan(
                files_copy, STATE['pad_odd_files'], STATE['pass1_reverse'], STATE['pass2_reverse'], STATE['sheets_per_set']
            )
            with STATE_LOCK:
                STATE['merged_pdf'] = merged_pdf
                STATE['total_sheets'] = total_pages // 2
                STATE['sets'] = sets
                STATE['current_set_idx'] = 0

            threading.Thread(target=run_pass_worker, args=(1,), daemon=True).start()
            self._send_json({'ok': True, 'num_sets': len(sets), 'total_sheets': total_pages // 2})

        elif parsed.path == '/api/start_pass2':
            with STATE_LOCK:
                if STATE['phase'] != 'WAITING_FOR_FLIP':
                    self._send_json({'error': 'Not waiting for flip right now.'}, 400)
                    return
            threading.Thread(target=run_pass_worker, args=(2,), daemon=True).start()
            self._send_json({'ok': True})

        elif parsed.path == '/api/start_next_set':
            with STATE_LOCK:
                if STATE['phase'] != 'SET_DONE':
                    self._send_json({'error': 'Not waiting to start next set.'}, 400)
                    return
            threading.Thread(target=run_pass_worker, args=(1,), daemon=True).start()
            self._send_json({'ok': True})

        elif parsed.path == '/api/resume_pass2_from_page':
            # Recovery after double-feed: pass logical 1-based even page number to resume from
            body = self._read_json()
            from_page = int(body.get('from_page', 0))
            with STATE_LOCK:
                s_idx = STATE['current_set_idx']
                cur_set = STATE['sets'][s_idx]
                p2 = cur_set['pass2_pages']
                target_idx = from_page - 1
                if target_idx not in p2:
                    self._send_json({'error': f'Page {from_page} is not an even page in Set {cur_set["set_num"]} (valid: {[x+1 for x in p2]})'}, 400)
                    return
                pos = p2.index(target_idx)
                remaining = p2[pos:]
            log_msg(f'RECOVERY: Resuming Pass 2 from page {from_page} -> remaining pages: {[x+1 for x in remaining]}')
            threading.Thread(target=run_pass_worker, args=(2, remaining), daemon=True).start()
            self._send_json({'ok': True, 'remaining_pages': [x + 1 for x in remaining]})

        elif parsed.path == '/api/abort':
            with STATE_LOCK:
                STATE['abort_flag'] = True
            self._send_json({'ok': True})
        else:
            self.send_error(404)


if __name__ == '__main__':
    print(f'Skoder Manual Duplex Batch Printer running at http://localhost:{PORT}')
    server = ThreadingHTTPServer(('127.0.0.1', PORT), Handler)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
