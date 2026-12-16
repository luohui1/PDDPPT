"""Lightweight local HTTP Studio workbench for OpenPPT brief editing, previewing, and PPTX export."""
from __future__ import annotations

from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import json
from pathlib import Path
import tempfile
from urllib.parse import urlparse

from .engines.composer import build_deck
from .library.loader import load_motifs_index, load_priors
from .palettes import PALETTES

_STUDIO_HTML = """<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width,initial-scale=1" />
<title>OpenPPT Studio</title>
<style>
  :root { --bg: #0b1120; --card: #111827; --border: #1e293b; --fg: #f8fafc; --muted: #94a3b8; --acc: #38bdf8; }
  body { margin: 0; font-family: system-ui, "Microsoft YaHei", sans-serif; background: var(--bg); color: var(--fg); }
  header { padding: 16px 24px; border-bottom: 1px solid var(--border); display: flex; justify-content: space-between; align-items: center; }
  main { display: grid; grid-template-columns: 1.1fr 0.9fr; gap: 20px; padding: 20px 24px; max-width: 1400px; margin: 0 auto; }
  .panel { background: var(--card); border: 1px solid var(--border); border-radius: 12px; padding: 16px; }
  textarea { width: 100%; height: 460px; background: #060a14; color: #e2e8f0; border: 1px solid var(--border); border-radius: 8px; padding: 12px; font-family: ui-monospace, monospace; font-size: 13px; box-sizing: border-box; }
  button { background: var(--acc); color: #041222; border: none; border-radius: 8px; padding: 10px 16px; font-weight: 700; cursor: pointer; margin-right: 8px; }
  .palettes { display: grid; grid-template-columns: repeat(auto-fill, minmax(170px, 1fr)); gap: 10px; margin-top: 10px; }
  .pal { border: 1px solid var(--border); border-radius: 8px; padding: 8px; font-size: 12px; background: #0f172a; }
  .swatches { display: flex; gap: 4px; margin-top: 6px; }
  .sw { width: 18px; height: 18px; border-radius: 4px; border: 1px solid rgba(255,255,255,0.2); }
  pre { white-space: pre-wrap; font-size: 12px; color: var(--muted); max-height: 240px; overflow: auto; }
</style>
</head>
<body>
<header>
  <div><strong>OpenPPT Studio</strong> <span style="color:var(--muted);margin-left:8px;">Dual-Flagship Native PPTX Workbench</span></div>
  <div id="stats" style="color:var(--muted);font-size:13px;">Loading library...</div>
</header>
<main>
  <section class="panel">
    <h3 style="margin-top:0;">OpenPPT-IR Brief (JSON)</h3>
    <textarea id="briefBox"></textarea>
    <div style="margin-top:12px;">
      <button onclick="buildAndDownload()">Build &amp; Download .pptx</button>
      <button onclick="auditOnly()" style="background:#334155;color:#f8fafc;">Validate / Audit</button>
    </div>
  </section>
  <section class="panel">
    <h3 style="margin-top:0;">Curated Dual-Flagship Palettes</h3>
    <div id="palettes" class="palettes"></div>
    <h3>Build Report</h3>
    <pre id="reportBox">Ready.</pre>
  </section>
</main>
<script>
const sample = {
  topic: "OpenPPT 双旗舰演示引擎",
  subtitle: "语料蒸馏原生矢量工艺与自动约束排版",
  presenter: "OpenPPT Team",
  mode: "scientific",
  palette: "nsfc_navy",
  chapters: ["背景痛点", "架构路线", "实证对比"],
  slides: [
    { archetype: "cover", title: "OpenPPT 开源引擎", subtitle: "原生可编辑 PPTX 自动生成架构" },
    { archetype: "bento_cards", chapter_index: 0, title: "核心设计原则", units: [
      { badge: "01", title: "高密度矢量工艺", body: "基于双库语料蒸馏 **30+** 原语组件" },
      { badge: "02", title: "零重叠确定排版", body: "真实字形测量与自动分页" }
    ]}
  ]
};
document.getElementById("briefBox").value = JSON.stringify(sample, null, 2);
fetch("/api/info").then(r => r.json()).then(d => {
  document.getElementById("stats").textContent = `Palettes: ${Object.keys(d.palettes).length} | Distilled Motifs: ${d.motifs_count}`;
  const grid = document.getElementById("palettes");
  for (const [k, p] of Object.entries(d.palettes)) {
    const el = document.createElement("div");
    el.className = "pal";
    el.innerHTML = `<div><strong>${k}</strong> (${p.mode})</div><div class="swatches">` +
      [p.stage_bg, p.primary, p.accent, p.highlight].map(c => `<span class="sw" style="background:#${c}"></span>`).join("") + `</div>`;
    grid.appendChild(el);
  }
});
async function auditOnly() {
  const brief = JSON.parse(document.getElementById("briefBox").value);
  const r = await fetch("/api/build", { method: "POST", headers: {"Content-Type": "application/json"}, body: JSON.stringify({ brief }) });
  const data = await r.json();
  document.getElementById("reportBox").textContent = JSON.stringify(data.report || data, null, 2);
}
async function buildAndDownload() {
  const brief = JSON.parse(document.getElementById("briefBox").value);
  const r = await fetch("/api/export", { method: "POST", headers: {"Content-Type": "application/json"}, body: JSON.stringify({ brief }) });
  if (!r.ok) {
    document.getElementById("reportBox").textContent = await r.text();
    return;
  }
  const blob = await r.blob();
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = "openppt_deck.pptx";
  a.click();
}
</script>
</body>
</html>
"""


def create_studio_server(host: str = "127.0.0.1", port: int = 8788) -> ThreadingHTTPServer:
    """Create a loopback-bound OpenPPT Studio HTTP server."""

    class Handler(BaseHTTPRequestHandler):
        def log_message(self, format: str, *args: object) -> None:
            return

        def _send_json(self, status: int, obj: object) -> None:
            raw = json.dumps(obj, ensure_ascii=False).encode("utf-8")
            self.send_response(status)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(raw)))
            self.end_headers()
            self.wfile.write(raw)

        def do_GET(self) -> None:
            path = urlparse(self.path).path
            if path in ("/", "/index.html"):
                raw = _STUDIO_HTML.encode("utf-8")
                self.send_response(HTTPStatus.OK)
                self.send_header("Content-Type", "text/html; charset=utf-8")
                self.send_header("Content-Length", str(len(raw)))
                self.end_headers()
                self.wfile.write(raw)
            elif path == "/api/info":
                pal_out = {
                    k: {"mode": v.mode, "stage_bg": v.stage_bg, "primary": v.primary, "accent": v.accent, "highlight": v.highlight}
                    for k, v in PALETTES.items()
                }
                self._send_json(HTTPStatus.OK, {
                    "version": "0.1.0",
                    "palettes": pal_out,
                    "motifs_count": len(load_motifs_index()),
                    "priors": load_priors(),
                })
            else:
                self._send_json(HTTPStatus.NOT_FOUND, {"error": "Not found"})

        def do_POST(self) -> None:
            path = urlparse(self.path).path
            length = int(self.headers.get("Content-Length", "0") or 0)
            if length <= 0 or length > 2_000_000:
                self._send_json(HTTPStatus.BAD_REQUEST, {"error": "Invalid payload size"})
                return
            try:
                body = json.loads(self.rfile.read(length).decode("utf-8"))
                brief = body.get("brief", body)
                if path == "/api/build":
                    _, report = build_deck(brief)
                    self._send_json(HTTPStatus.OK, {"status": "ok", "report": report})
                elif path == "/api/export":
                    with tempfile.TemporaryDirectory() as tmpd:
                        out_p = Path(tmpd) / "deck.pptx"
                        pptx_bytes, _ = build_deck(brief, out_path=out_p)
                    self.send_response(HTTPStatus.OK)
                    self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.presentationml.presentation")
                    self.send_header("Content-Length", str(len(pptx_bytes)))
                    self.end_headers()
                    self.wfile.write(pptx_bytes)
                else:
                    self._send_json(HTTPStatus.NOT_FOUND, {"error": "Not found"})
            except Exception as exc:
                self._send_json(HTTPStatus.BAD_REQUEST, {"error": str(exc)})

    return ThreadingHTTPServer((host, port), Handler)
