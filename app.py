from __future__ import annotations

import difflib
import html
import importlib.util
import os
import re
import shutil
import uuid
from pathlib import Path

from flask import Flask, jsonify, request, send_from_directory


ROOT = Path(__file__).resolve().parent
DATA_DIR = Path(os.environ.get("DATA_DIR", ROOT / "data"))
UPLOAD_DIR = DATA_DIR / "uploads"
REPORT_DIR = DATA_DIR / "reports"

LOCAL_DOC_DIFF_SCRIPT = ROOT / "doc-diff-skill" / "scripts" / "docx_compare.py"
SYSTEM_DOC_DIFF_SCRIPT = Path(r"C:\Users\weimx\.codex\skills\doc-diff\scripts\docx_compare.py")
DOC_DIFF_SCRIPT = LOCAL_DOC_DIFF_SCRIPT if LOCAL_DOC_DIFF_SCRIPT.exists() else SYSTEM_DOC_DIFF_SCRIPT

TEXT_EXTENSIONS = {
    ".txt",
    ".md",
    ".csv",
    ".json",
    ".xml",
    ".html",
    ".css",
    ".js",
    ".ts",
    ".tsx",
    ".jsx",
    ".py",
    ".java",
    ".c",
    ".cpp",
    ".h",
    ".hpp",
    ".cs",
    ".go",
    ".rs",
    ".sql",
    ".yaml",
    ".yml",
    ".toml",
}

app = Flask(__name__, static_folder="static", static_url_path="/static")
app.config["MAX_CONTENT_LENGTH"] = int(os.environ.get("MAX_UPLOAD_MB", "25")) * 1024 * 1024


def ensure_dirs() -> None:
    UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
    REPORT_DIR.mkdir(parents=True, exist_ok=True)


def safe_name(name: str) -> str:
    base = Path(name or "upload").name
    base = re.sub(r"[^A-Za-z0-9._\-\u4e00-\u9fff]+", "_", base).strip("._")
    return base or "upload"


def load_docx_compare():
    if not DOC_DIFF_SCRIPT.exists():
        raise RuntimeError(f"doc-diff script not found: {DOC_DIFF_SCRIPT}")
    spec = importlib.util.spec_from_file_location("docx_compare", DOC_DIFF_SCRIPT)
    if spec is None or spec.loader is None:
        raise RuntimeError("Unable to load docx_compare.py")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def save_upload(storage, run_dir: Path, label: str) -> Path:
    filename = safe_name(storage.filename or f"{label}.bin")
    target = run_dir / f"{label}_{filename}"
    storage.save(target)
    if target.stat().st_size == 0:
        raise ValueError(f"{filename} 是空文件")
    return target


def decode_text(path: Path) -> list[str]:
    raw = path.read_bytes()
    for encoding in ("utf-8-sig", "utf-8", "gb18030", "utf-16"):
        try:
            return raw.decode(encoding).splitlines()
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="replace").splitlines()


def risk_for_line(line: str) -> str:
    high_terms = ("违约", "赔偿", "解除", "终止", "罚款", "责任", "保证金", "%", "‰")
    medium_terms = ("金额", "日期", "期限", "义务", "价格", "费用")
    if any(term in line for term in high_terms):
        return "高风险"
    if any(term in line for term in medium_terms):
        return "中风险"
    return "低风险"


def generate_text_report(file_a: Path, file_b: Path, output_html: Path) -> dict:
    lines_a = decode_text(file_a)
    lines_b = decode_text(file_b)
    diff = list(
        difflib.unified_diff(
            lines_a,
            lines_b,
            fromfile=file_a.name,
            tofile=file_b.name,
            lineterm="",
        )
    )
    additions = [line[1:] for line in diff if line.startswith("+") and not line.startswith("+++")]
    deletions = [line[1:] for line in diff if line.startswith("-") and not line.startswith("---")]
    high_count = sum(1 for line in additions + deletions if risk_for_line(line) == "高风险")
    medium_count = sum(1 for line in additions + deletions if risk_for_line(line) == "中风险")

    rows = []
    for line in diff:
        escaped = html.escape(line)
        if line.startswith("+") and not line.startswith("+++"):
            rows.append(f'<tr class="added"><td>+</td><td>{escaped}</td><td>{risk_for_line(line)}</td></tr>')
        elif line.startswith("-") and not line.startswith("---"):
            rows.append(f'<tr class="deleted"><td>-</td><td>{escaped}</td><td>{risk_for_line(line)}</td></tr>')
        elif line.startswith("@@"):
            rows.append(f'<tr class="chunk"><td></td><td>{escaped}</td><td>位置</td></tr>')
        else:
            rows.append(f"<tr><td></td><td>{escaped}</td><td></td></tr>")

    report = f"""<!doctype html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>文件差异报告</title>
  <style>
    body {{ margin: 0; font-family: Arial, "Microsoft YaHei", sans-serif; color: #202124; background: #f6f7f9; }}
    header {{ padding: 28px 36px; background: #1f2937; color: white; }}
    main {{ padding: 28px 36px 48px; }}
    .summary {{ display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 12px; margin-bottom: 20px; }}
    .metric {{ background: white; border: 1px solid #d8dee7; border-radius: 8px; padding: 14px; }}
    .metric strong {{ display: block; font-size: 24px; margin-top: 4px; }}
    table {{ width: 100%; border-collapse: collapse; background: white; border: 1px solid #d8dee7; }}
    td {{ border-bottom: 1px solid #e5e7eb; padding: 8px 10px; vertical-align: top; font-family: Consolas, monospace; white-space: pre-wrap; }}
    td:first-child {{ width: 42px; text-align: center; font-weight: 700; }}
    td:last-child {{ width: 92px; font-family: Arial, "Microsoft YaHei", sans-serif; }}
    .added {{ background: #e8f7ee; }}
    .deleted {{ background: #fdecec; text-decoration-color: #b42318; }}
    .chunk {{ background: #edf2ff; color: #1d4ed8; }}
  </style>
</head>
<body>
  <header>
    <h1>文件差异报告</h1>
    <p>{html.escape(file_a.name)} 与 {html.escape(file_b.name)}</p>
  </header>
  <main>
    <section class="summary">
      <div class="metric">新增行<strong>{len(additions)}</strong></div>
      <div class="metric">删除行<strong>{len(deletions)}</strong></div>
      <div class="metric">高风险<strong>{high_count}</strong></div>
      <div class="metric">中风险<strong>{medium_count}</strong></div>
    </section>
    <table>{''.join(rows) if rows else '<tr><td></td><td>未发现文本差异</td><td>低风险</td></tr>'}</table>
  </main>
</body>
</html>"""
    output_html.write_text(report, encoding="utf-8")
    return {
        "changes": len(additions) + len(deletions),
        "highRisk": high_count,
        "mediumRisk": medium_count,
        "mode": "text",
    }


def compare_files(file_a: Path, file_b: Path, output_html: Path) -> dict:
    suffix_a = file_a.suffix.lower()
    suffix_b = file_b.suffix.lower()
    if suffix_a == ".docx" and suffix_b == ".docx":
        module = load_docx_compare()
        diffs = module.run_comparison(str(file_a), str(file_b), str(output_html))
        risk_counts = {"high": 0, "medium": 0, "low": 0}
        for item in diffs:
            risk = item.get("risk", "low")
            risk_counts[risk] = risk_counts.get(risk, 0) + 1
        return {
            "changes": len(diffs),
            "highRisk": risk_counts["high"],
            "mediumRisk": risk_counts["medium"],
            "mode": "docx",
        }
    if suffix_a in TEXT_EXTENSIONS and suffix_b in TEXT_EXTENSIONS:
        return generate_text_report(file_a, file_b, output_html)
    raise ValueError("当前页面支持 .docx 以及常见文本、代码、CSV、JSON、Markdown 文件。")


@app.get("/")
def index():
    return app.send_static_file("index.html")


@app.get("/healthz")
def healthz():
    return {"ok": True}


@app.post("/compare")
def compare():
    ensure_dirs()
    try:
        if "fileA" not in request.files or "fileB" not in request.files:
            raise ValueError("请上传两个文件。")
        run_id = uuid.uuid4().hex
        run_dir = UPLOAD_DIR / run_id
        run_dir.mkdir(parents=True, exist_ok=True)
        file_a = save_upload(request.files["fileA"], run_dir, "a")
        file_b = save_upload(request.files["fileB"], run_dir, "b")
        report_path = REPORT_DIR / f"{run_id}.html"
        summary = compare_files(file_a, file_b, report_path)
        return jsonify(
            {
                "ok": True,
                "reportUrl": f"/data/reports/{report_path.name}",
                "summary": summary,
            }
        )
    except Exception as exc:
        return jsonify({"ok": False, "error": str(exc)}), 400


@app.get("/data/reports/<path:filename>")
def report(filename: str):
    return send_from_directory(REPORT_DIR, filename)


if __name__ == "__main__":
    ensure_dirs()
    port = int(os.environ.get("PORT", "8765"))
    app.run(host="0.0.0.0", port=port)
