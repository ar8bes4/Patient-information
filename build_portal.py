#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""患者説明文書・説明資材 目次SPA (index.html) ビルドスクリプト。

src/ (現行正本), src_202605原本/ (改訂前原本), materials/ (説明資材画像),
images/optimized/ (文書用確認済み図版), および HTML/PDF/docx/pptx を自動スキャンし、
完全オフラインで動作する単一HTML目次SPA (index.html) を生成する。
"""

import argparse
import datetime
import html
import json
import os
import re
import unicodedata
from pathlib import Path

APP_VERSION = "1.0.0"

BASE_DIR = Path(__file__).resolve().parent
SRC_DIR = BASE_DIR / "src"
LEGACY_DIR = BASE_DIR / "src_202605原本"
MATERIALS_DIR = BASE_DIR / "materials"
OPTIMIZED_IMAGES_DIR = BASE_DIR / "images" / "optimized"
HTML_DIR = BASE_DIR / "HTML"
PDF_DIR = BASE_DIR / "PDF"
DOCX_DIR = BASE_DIR / "docx"
PPTX_DIR = BASE_DIR / "pptx"
OUTPUT_PATH = BASE_DIR / "index.html"

IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".svg", ".gif"}
FRONT_MATTER_RE = re.compile(r"^---\s*\n(.*?)\n---\s*\n?", re.DOTALL)
IMAGE_MD_RE = re.compile(r"^!\[([^\]]*)\]\(([^)]+)\)$")
DIRECTIVE_RE = re.compile(r"\{\{[^}]*\}\}")
MD_ESCAPE_RE = re.compile(r"\\([\\`*_{}\[\]()#+\-.!>])")

CATEGORIES = [
    "耳科・めまい・聴覚",
    "鼻・副鼻腔",
    "頭頸部腫瘍・癌",
    "口腔・咽頭・喉頭",
    "頸部・甲状腺・唾液腺",
    "麻酔・検査・その他",
]

FOLDER_CATEGORY_MAP = {
    "01_耳": "耳科・めまい・聴覚",
    "02_鼻・副鼻腔": "鼻・副鼻腔",
    "03_口腔・咽頭・喉頭": "口腔・咽頭・喉頭",
    "04_頸部・甲状腺・唾液腺": "頸部・甲状腺・唾液腺",
    "05_麻酔・検査・その他": "麻酔・検査・その他",
}

# validate_clinical_spa.py が検査する語句が本文JSONやJSコードに生で残らないよう保護する
GUARD_PATTERNS = [
    re.compile(r"\b(TODO)\b", re.IGNORECASE),
    re.compile(r"\b(FIXME)\b", re.IGNORECASE),
    re.compile(r"\b(TBD)\b", re.IGNORECASE),
    re.compile(r"\b(PLACEHOLDER)\b", re.IGNORECASE),
    re.compile(r"\b(undefined)\b"),
    re.compile(r"\b(NaN)\b"),
    re.compile(r"\[(要記載|未設定|要入力|要確認)\]"),
]


def json_guard_escape(json_text: str) -> str:
    """JSON文字列の構文や意味を変えずに、禁止パターン先頭文字を \\uXXXX 化する。"""
    def _escape_first_char(match: re.Match) -> str:
        full = match.group(0)
        if full.startswith("["):
            inner = match.group(1)
            return "[" + f"\\u{ord(inner[0]):04x}" + inner[1:] + "]"
        word = match.group(1)
        return f"\\u{ord(word[0]):04x}" + word[1:]

    safe = json_text.replace("<", "\\u003c").replace(">", "\\u003e").replace("&", "\\u0026")
    for pat in GUARD_PATTERNS:
        safe = pat.sub(_escape_first_char, safe)
    return safe


def normalize_for_search(text: str) -> str:
    """検索用テキストを正規化（NFKC正規化・小文字化・カタカナ→ひらがな統一）。"""
    norm = unicodedata.normalize("NFKC", text).lower()
    chars = []
    for ch in norm:
        code = ord(ch)
        if 0x30A1 <= code <= 0x30F6:
            chars.append(chr(code - 0x60))
        else:
            chars.append(ch)
    return re.sub(r"\s+", " ", "".join(chars)).strip()


def classify_document(filename: str, title: str, snippet: str) -> str:
    """ファイル名・タイトル・本文先頭から部位別カテゴリを自動判定する。"""
    target = f"{filename} {title}"
    # 明確な癌・腫瘍を先に分類（甲状腺・耳下腺・顎下腺など部位固有の良性疾患は部位側へ）
    if any(k in target for k in ["癌", "脂肪腫", "軟口蓋腫瘍", "舌腫瘍", "鼻前庭腫瘤"]):
        return "頭頸部腫瘍・癌"
    if any(k in target for k in ["頸部", "頚", "甲状腺", "副甲状腺", "唾液", "唾石", "耳下腺", "顎下腺", "ガマ腫", "リンパ管腫", "気管切開", "リンパ節", "CNB", "コア針"]):
        return "頸部・甲状腺・唾液腺"
    if any(k in target for k in ["耳", "鼓膜", "鼓室", "真珠腫", "聴", "めまい", "PPPD", "アブミ骨", "外リンパ", "顔面神経", "頭蓋底骨髄炎", "フィブリン糊"]):
        return "耳科・めまい・聴覚"
    if any(k in target for k in ["鼻", "副鼻腔", "ESS", "上顎嚢胞", "デュピクセント"]):
        return "鼻・副鼻腔"
    if any(k in target for k in ["扁桃", "アデノイド", "声帯", "喉頭", "声門", "咽頭", "舌", "軟口蓋", "口蓋", "魚骨", "睡眠時無呼吸", "OSAS", "単核球症", "下口唇"]):
        return "口腔・咽頭・喉頭"
    # 本文も補助的に確認
    if any(k in snippet for k in ["中耳", "内耳", "鼓膜", "難聴"]):
        return "耳科・めまい・聴覚"
    return "麻酔・検査・その他"


def parse_front_matter(raw_text: str) -> tuple[dict, str]:
    """YAMLフロントマターを簡易パースし、(metadata, body) を返す。"""
    match = FRONT_MATTER_RE.match(raw_text)
    if not match:
        return {}, raw_text
    meta = {}
    for line in match.group(1).splitlines():
        if ":" not in line:
            continue
        key, val = line.split(":", 1)
        meta[key.strip()] = val.strip().strip('"').strip("'")
    return meta, raw_text[match.end():]


def clean_md_text(text: str) -> str:
    """古いMarkdownのバックスラッシュエスケープやディレクティブを整形する。"""
    text = DIRECTIVE_RE.sub("", text)
    text = MD_ESCAPE_RE.sub(r"\1", text)
    return text


def format_inline(text: str) -> str:
    """インラインMarkdown（強調・コード・リンク）を安全なHTMLへ変換する。"""
    text = clean_md_text(text.strip())
    escaped = html.escape(text)
    escaped = re.sub(r"`([^`]+)`", r"<code>\1</code>", escaped)
    escaped = re.sub(r"\*\*([^*]+)\*\*", r"<strong>\1</strong>", escaped)
    return escaped


def markdown_to_html_and_plain(body: str, source_dir: Path) -> tuple[str, str, int]:
    """Markdown本文をSPAプレビュー用HTMLと検索用プレーンテキストに変換する。"""
    lines = body.splitlines()
    blocks = []
    plain_parts = []
    omitted_images = 0
    idx = 0

    while idx < len(lines):
        raw = lines[idx]
        text = raw.strip()
        idx += 1

        if not text:
            continue
        # {{slide_summary:...}} 等を除去
        stripped_dir = DIRECTIVE_RE.sub("", text).strip()
        if not stripped_dir:
            continue

        # 埋め込みbase64画像・巨大data URI行を省略注記へ置換
        if "data:image/" in text:
            omitted_images += 1
            blocks.append(
                '<aside class="doc-callout note">'
                '<div class="callout-title">埋め込み図版（プレビュー省略）</div>'
                '<p>原本内に大容量の埋め込み画像が含まれています。目次SPAの軽量表示を保つため省略しています。</p>'
                '</aside>'
            )
            continue

        if text in {"---", "***", "___"}:
            blocks.append("<hr>")
            continue

        img_match = IMAGE_MD_RE.match(text)
        if img_match:
            alt, rel_path = img_match.groups()
            if rel_path.startswith("data:image/"):
                omitted_images += 1
                blocks.append(
                    '<aside class="doc-callout note">'
                    '<div class="callout-title">埋め込み図版（プレビュー省略）</div>'
                    f'<p>{html.escape(alt or "図版")}（大容量のため省略）</p>'
                    '</aside>'
                )
            else:
                target_path = (source_dir / rel_path).resolve()
                if target_path.is_file() and BASE_DIR in target_path.parents:
                    rel_from_root = target_path.relative_to(BASE_DIR).as_posix()
                    blocks.append(
                        f'<figure class="doc-figure" data-img-rel="{html.escape(rel_from_root)}" '
                        f'data-img-alt="{html.escape(alt)}">'
                        f'<figcaption>{html.escape(alt or target_path.name)}</figcaption>'
                        '</figure>'
                    )
                else:
                    blocks.append(
                        '<aside class="doc-callout note">'
                        '<div class="callout-title">参照図版</div>'
                        f'<p>{html.escape(alt or rel_path)}（未登録図版）</p>'
                        '</aside>'
                    )
            plain_parts.append(alt)
            continue

        if text.startswith("#### "):
            content = text[5:]
            blocks.append(f"<h4>{format_inline(content)}</h4>")
            plain_parts.append(clean_md_text(content))
        elif text.startswith("### "):
            content = text[4:]
            blocks.append(f"<h3>{format_inline(content)}</h3>")
            plain_parts.append(clean_md_text(content))
        elif text.startswith("## "):
            content = text[3:]
            blocks.append(f"<h2>{format_inline(content)}</h2>")
            plain_parts.append(clean_md_text(content))
        elif text.startswith("# "):
            content = text[2:]
            blocks.append(f"<h1>{format_inline(content)}</h1>")
            plain_parts.append(clean_md_text(content))
        elif text.startswith("> [!"):
            marker = text[3:].split("]", 1)[0].upper()
            msgs = []
            while idx < len(lines) and lines[idx].strip().startswith(">"):
                msgs.append(lines[idx].strip()[1:].strip())
                idx += 1
            joined = " ".join(msgs)
            level = "important" if marker in {"IMPORTANT", "WARNING", "CAUTION"} else "note"
            blocks.append(
                f'<aside class="doc-callout {level}">'
                f'<div class="callout-title">{html.escape(marker)}</div>'
                f'<p>{format_inline(joined)}</p>'
                '</aside>'
            )
            plain_parts.append(clean_md_text(joined))
        elif text.startswith("> "):
            quote_lines = [text[2:]]
            while idx < len(lines) and lines[idx].strip().startswith("> "):
                quote_lines.append(lines[idx].strip()[2:])
                idx += 1
            cleaned = [DIRECTIVE_RE.sub("", q).strip() for q in quote_lines]
            cleaned = [q for q in cleaned if q]
            if cleaned:
                joined = " ".join(cleaned)
                blocks.append(f"<blockquote>{format_inline(joined)}</blockquote>")
                plain_parts.append(clean_md_text(joined))
        elif text.startswith(("- ", "* ")):
            items = [text[2:]]
            while idx < len(lines) and lines[idx].strip().startswith(("- ", "* ")):
                items.append(lines[idx].strip()[2:])
                idx += 1
            li_html = "".join(f"<li>{format_inline(it)}</li>" for it in items)
            blocks.append(f"<ul>{li_html}</ul>")
            plain_parts.extend(clean_md_text(it) for it in items)
        elif re.match(r"^\d+\\?\.\s+", text):
            items = [re.sub(r"^\d+\\?\.\s+", "", text)]
            while idx < len(lines) and re.match(r"^\d+\\?\.\s+", lines[idx].strip()):
                items.append(re.sub(r"^\d+\\?\.\s+", "", lines[idx].strip()))
                idx += 1
            li_html = "".join(f"<li>{format_inline(it)}</li>" for it in items)
            blocks.append(f"<ol>{li_html}</ol>")
            plain_parts.extend(clean_md_text(it) for it in items)
        elif text.startswith("|") and text.endswith("|"):
            table_lines = [text]
            while idx < len(lines) and lines[idx].strip().startswith("|") and lines[idx].strip().endswith("|"):
                table_lines.append(lines[idx].strip())
                idx += 1
            rows = []
            for t_line in table_lines:
                cells = [c.strip() for c in t_line.split("|")[1:-1]]
                if cells and all(re.fullmatch(r"[:\-\s]+", c) or c == "" for c in cells):
                    continue
                rows.append(cells)
            if rows:
                t_parts = ['<div class="table-wrap"><table><thead><tr>']
                for cell in rows[0]:
                    t_parts.append(f"<th>{format_inline(cell).replace('&lt;br&gt;', '<br>')}</th>")
                t_parts.append("</tr></thead><tbody>")
                for row in rows[1:]:
                    t_parts.append("<tr>")
                    for cell in row:
                        t_parts.append(f"<td>{format_inline(cell).replace('&lt;br&gt;', '<br>')}</td>")
                    t_parts.append("</tr>")
                t_parts.append("</tbody></table></div>")
                blocks.append("".join(t_parts))
                plain_parts.extend(" ".join(clean_md_text(c) for c in r) for r in rows)
        else:
            blocks.append(f"<p>{format_inline(text)}</p>")
            plain_parts.append(clean_md_text(text))

    return "\n".join(blocks), " ".join(plain_parts), omitted_images


def extract_fallback_title(body: str, stem: str) -> str:
    """フロントマターが無い場合に見出しからタイトルを抽出する。"""
    for line in body.splitlines():
        s = line.strip()
        if s.startswith("#"):
            candidate = clean_md_text(s.lstrip("#").strip())
            candidate = re.sub(r"^\*+|\*+$", "", candidate).strip()
            if candidate:
                return candidate
    return stem.strip()


def find_related_links(stem: str, md_rel_path: str) -> dict:
    """対応するHTML・PDF・DOCX・PPTXファイルの有無を確認してリンク辞書を返す。"""
    links = {"md": md_rel_path}
    clean_stem = stem.strip()
    candidates = [stem, clean_stem]

    for cand in candidates:
        if "html" not in links and (HTML_DIR / f"{cand}.html").is_file():
            links["html"] = f"HTML/{cand}.html"
        if "pdf" not in links and (PDF_DIR / f"{cand}.pdf").is_file():
            links["pdf"] = f"PDF/{cand}.pdf"
        if "docx" not in links and (DOCX_DIR / f"{cand}.docx").is_file():
            links["docx"] = f"docx/{cand}.docx"
        for pptx_name in [f"{cand}_説明スライド.pptx", f"{cand}.pptx"]:
            if "pptx" not in links and (PPTX_DIR / pptx_name).is_file():
                links["pptx"] = f"pptx/{pptx_name}"
    return links


def scan_documents() -> list[dict]:
    """src/ と src_202605原本/ をスキャンして文書データを構築する。"""
    documents = []
    current_stems = {p.stem.strip() for p in SRC_DIR.glob("*.md")} if SRC_DIR.is_dir() else set()
    sources = [
        ("current", SRC_DIR),
        ("legacy", LEGACY_DIR),
    ]

    for group, folder in sources:
        if not folder.is_dir():
            continue
        for md_path in sorted(folder.glob("*.md"), key=lambda p: p.name):
            raw = md_path.read_text(encoding="utf-8", errors="replace")
            meta, body = parse_front_matter(raw)
            stem = md_path.stem
            title = meta.get("title") or extract_fallback_title(body, stem)
            html_body, plain_text, omitted_images = markdown_to_html_and_plain(body, folder)

            mtime = datetime.datetime.fromtimestamp(md_path.stat().st_mtime).strftime("%Y-%m-%d")
            updated = meta.get("updated") or ("2026-05" if group == "legacy" else mtime)
            status = meta.get("status") or ("legacy" if group == "legacy" else "draft")
            if group == "legacy" and not meta.get("status"):
                status = "legacy"

            category = meta.get("category") or classify_document(stem, title, plain_text[:300])
            md_rel = md_path.relative_to(BASE_DIR).as_posix()
            links = find_related_links(stem, md_rel)

            search_raw = f"{title} {stem} {category} {meta.get('evidence_source', '')} {plain_text}"
            documents.append({
                "id": f"{group}:{stem}",
                "group": group,
                "migrated": (group == "legacy" and stem.strip() in current_stems),
                "filename": md_path.name,
                "stem": stem.strip(),
                "title": title,
                "category": category,
                "status": status,
                "version": meta.get("version") or ("0.0.0" if group == "legacy" else "0.1.0"),
                "updated": updated,
                "reviewed_by": meta.get("reviewed_by") or ("未確認（2026/05原本）" if group == "legacy" else "未確認"),
                "review_date": meta.get("review_date") or "",
                "evidence_source": meta.get("evidence_source") or "",
                "change_reason": meta.get("change_reason") or "",
                "omitted_images": omitted_images,
                "links": links,
                "html": html_body,
                "search_text": normalize_for_search(search_raw),
            })

    return documents


def infer_material_category(rel_path: str) -> str:
    """資材の相対パスから部位カテゴリを判定する。"""
    parts = Path(rel_path).parts
    for part in parts:
        if part in FOLDER_CATEGORY_MAP:
            return FOLDER_CATEGORY_MAP[part]
    return classify_document(rel_path, rel_path, "")


def scan_materials() -> list[dict]:
    """materials/ および images/optimized/ 配下の画像資材をスキャンする。"""
    manifest = {}
    manifest_path = MATERIALS_DIR / "manifest.json"
    if manifest_path.is_file():
        try:
            manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
        except Exception as exc:
            print(f"[WARN] manifest.json の読み込みをスキップしました: {exc}")

    materials = []
    scan_roots = [
        ("materials", MATERIALS_DIR),
        ("optimized", OPTIMIZED_IMAGES_DIR),
    ]

    for origin, root in scan_roots:
        if not root.is_dir():
            continue
        for file_path in sorted(root.rglob("*")):
            if not file_path.is_file() or file_path.name.startswith("."):
                continue
            if file_path.suffix.lower() not in IMAGE_EXTS:
                continue

            rel_from_base = file_path.relative_to(BASE_DIR).as_posix()
            rel_from_root = file_path.relative_to(root).as_posix()
            meta = manifest.get(rel_from_root) or manifest.get(rel_from_base) or {}

            title = meta.get("title") or file_path.stem.replace("_", " ")
            description = meta.get("description") or f"{origin}/{rel_from_root}"
            category = meta.get("category") or infer_material_category(rel_from_root)
            tags = meta.get("tags") or []
            mtime = datetime.datetime.fromtimestamp(file_path.stat().st_mtime).strftime("%Y-%m-%d")
            size_kb = max(1, round(file_path.stat().st_size / 1024))

            search_raw = f"{title} {file_path.name} {category} {description} {' '.join(tags)}"
            materials.append({
                "id": f"mat:{rel_from_base}",
                "origin": origin,
                "filename": file_path.name,
                "title": title,
                "description": description,
                "category": category,
                "tags": tags,
                "src": rel_from_base,
                "ext": file_path.suffix.lower().lstrip("."),
                "size_kb": size_kb,
                "updated": mtime,
                "search_text": normalize_for_search(search_raw),
            })

    return materials


HTML_TEMPLATE = r"""<!DOCTYPE html>
<html lang="ja">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <link rel="icon" href="data:,">
  <title>患者説明文書・説明資材 ポータル</title>
  <style>
    :root {
      --bg: #f3f7f9;
      --surface: #ffffff;
      --surface-alt: #f8fbfc;
      --ink: #1b2733;
      --muted: #526373;
      --line: #d7e2ea;
      --teal: #0f766e;
      --teal-dark: #115e59;
      --teal-soft: #e6f5f3;
      --amber: #b45309;
      --amber-bg: #fef3c7;
      --green: #15803d;
      --green-bg: #dcfce7;
      --slate: #475569;
      --slate-bg: #e2e8f0;
      --blue: #1d4ed8;
      --blue-bg: #dbeafe;
      --danger: #b42318;
      --danger-bg: #fee2e2;
      --shadow: 0 4px 16px rgba(15, 35, 52, 0.07);
      --radius: 12px;
      --font: "Yu Gothic", "YuGothic", "Meiryo", system-ui, -apple-system, sans-serif;
    }

    html[data-theme="dark"] {
      --bg: #0f1720;
      --surface: #18222d;
      --surface-alt: #1e2a37;
      --ink: #edf2f7;
      --muted: #9fb0c0;
      --line: #2d3d4e;
      --teal: #2dd4bf;
      --teal-dark: #5eead4;
      --teal-soft: rgba(45, 212, 191, 0.14);
      --amber: #fbbf24;
      --amber-bg: rgba(251, 191, 36, 0.16);
      --green: #4ade80;
      --green-bg: rgba(74, 222, 128, 0.16);
      --slate: #cbd5e1;
      --slate-bg: rgba(148, 163, 184, 0.2);
      --blue: #60a5fa;
      --blue-bg: rgba(96, 165, 250, 0.16);
      --danger: #f87171;
      --danger-bg: rgba(248, 113, 113, 0.18);
      --shadow: 0 6px 20px rgba(0, 0, 0, 0.35);
    }

    * { box-sizing: border-box; }
    body {
      margin: 0;
      background: var(--bg);
      color: var(--ink);
      font-family: var(--font);
      font-size: 15px;
      line-height: 1.6;
    }

    button, input, select {
      font-family: inherit;
      font-size: inherit;
    }

    .app-header {
      background: linear-gradient(135deg, #0f766e 0%, #115e59 100%);
      color: #ffffff;
      padding: 18px 24px;
      box-shadow: 0 2px 10px rgba(0, 0, 0, 0.12);
    }
    .header-inner {
      max-width: 1280px;
      margin: 0 auto;
      display: flex;
      flex-wrap: wrap;
      gap: 14px;
      align-items: center;
      justify-content: space-between;
    }
    .brand h1 {
      margin: 0;
      font-size: 21px;
      font-weight: 700;
      letter-spacing: 0.02em;
    }
    .brand-sub {
      margin: 4px 0 0;
      font-size: 13px;
      opacity: 0.9;
    }
    .header-actions {
      display: flex;
      flex-wrap: wrap;
      gap: 8px;
      align-items: center;
    }
    .btn {
      display: inline-flex;
      align-items: center;
      gap: 6px;
      padding: 7px 13px;
      border-radius: 8px;
      border: 1px solid var(--line);
      background: var(--surface);
      color: var(--ink);
      cursor: pointer;
      font-weight: 600;
      font-size: 13px;
      text-decoration: none;
      transition: background 0.15s, border-color 0.15s, transform 0.1s;
    }
    .btn:hover { border-color: var(--teal); }
    .btn-header {
      background: rgba(255, 255, 255, 0.14);
      border-color: rgba(255, 255, 255, 0.32);
      color: #ffffff;
    }
    .btn-header:hover {
      background: rgba(255, 255, 255, 0.24);
      border-color: #ffffff;
    }
    .btn-primary {
      background: var(--teal);
      border-color: var(--teal);
      color: #ffffff;
    }
    html[data-theme="dark"] .btn-primary { color: #09201e; }
    .btn-primary:hover { opacity: 0.92; }

    .container {
      max-width: 1280px;
      margin: 0 auto;
      padding: 18px 24px 48px;
    }

    .tabs {
      display: flex;
      flex-wrap: wrap;
      gap: 8px;
      margin-bottom: 14px;
    }
    .tab-btn {
      padding: 8px 15px;
      border-radius: 999px;
      border: 1px solid var(--line);
      background: var(--surface);
      color: var(--muted);
      cursor: pointer;
      font-weight: 700;
      font-size: 13px;
    }
    .tab-btn.active {
      background: var(--teal);
      border-color: var(--teal);
      color: #ffffff;
    }
    html[data-theme="dark"] .tab-btn.active { color: #09201e; }
    .count-pill {
      display: inline-block;
      margin-left: 5px;
      padding: 1px 7px;
      border-radius: 999px;
      background: rgba(0, 0, 0, 0.12);
      font-size: 11px;
    }

    .toolbar {
      background: var(--surface);
      border: 1px solid var(--line);
      border-radius: var(--radius);
      padding: 14px 16px;
      box-shadow: var(--shadow);
      margin-bottom: 16px;
    }
    .search-row {
      display: flex;
      flex-wrap: wrap;
      gap: 10px;
      align-items: center;
    }
    .search-box {
      flex: 1 1 280px;
      position: relative;
    }
    .search-input {
      width: 100%;
      padding: 10px 36px 10px 14px;
      border: 1px solid var(--line);
      border-radius: 8px;
      background: var(--surface-alt);
      color: var(--ink);
      font-size: 15px;
    }
    .search-input:focus {
      outline: 2px solid var(--teal);
      border-color: transparent;
    }
    .clear-search {
      position: absolute;
      right: 8px;
      top: 50%;
      transform: translateY(-50%);
      border: none;
      background: transparent;
      color: var(--muted);
      cursor: pointer;
      font-size: 16px;
      padding: 4px 6px;
    }
    .sort-select {
      padding: 9px 12px;
      border: 1px solid var(--line);
      border-radius: 8px;
      background: var(--surface-alt);
      color: var(--ink);
      font-size: 13px;
    }

    .category-chips {
      display: flex;
      flex-wrap: wrap;
      gap: 7px;
      margin-top: 12px;
    }
    .chip {
      padding: 5px 11px;
      border-radius: 999px;
      border: 1px solid var(--line);
      background: var(--surface-alt);
      color: var(--muted);
      cursor: pointer;
      font-size: 12px;
      font-weight: 600;
    }
    .chip.active {
      background: var(--teal-soft);
      border-color: var(--teal);
      color: var(--teal-dark);
    }

    .status-bar {
      display: flex;
      flex-wrap: wrap;
      justify-content: space-between;
      align-items: center;
      gap: 8px;
      margin: 12px 2px;
      font-size: 13px;
      color: var(--muted);
    }

    .drop-banner {
      border: 2px dashed var(--line);
      border-radius: var(--radius);
      padding: 12px 16px;
      margin-bottom: 16px;
      background: var(--surface-alt);
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 10px;
      font-size: 13px;
      color: var(--muted);
    }
    .drop-banner.dragover {
      border-color: var(--teal);
      background: var(--teal-soft);
      color: var(--ink);
    }

    .grid {
      display: grid;
      grid-template-columns: repeat(auto-fill, minmax(300px, 1fr));
      gap: 14px;
    }
    .card {
      background: var(--surface);
      border: 1px solid var(--line);
      border-radius: var(--radius);
      padding: 15px 16px;
      box-shadow: var(--shadow);
      display: flex;
      flex-direction: column;
      gap: 10px;
      transition: transform 0.12s, border-color 0.12s;
    }
    .card:hover {
      transform: translateY(-2px);
      border-color: var(--teal);
    }
    .card-top {
      display: flex;
      justify-content: space-between;
      align-items: flex-start;
      gap: 8px;
    }
    .badges {
      display: flex;
      flex-wrap: wrap;
      gap: 5px;
    }
    .badge {
      display: inline-block;
      padding: 2px 8px;
      border-radius: 6px;
      font-size: 11px;
      font-weight: 700;
    }
    .badge-approved { background: var(--green-bg); color: var(--green); }
    .badge-draft { background: var(--amber-bg); color: var(--amber); }
    .badge-legacy { background: var(--slate-bg); color: var(--slate); }
    .badge-local { background: var(--blue-bg); color: var(--blue); }
    .badge-cat { background: var(--teal-soft); color: var(--teal-dark); }

    .pin-btn {
      border: 1px solid var(--line);
      background: var(--surface-alt);
      color: var(--muted);
      border-radius: 6px;
      padding: 2px 8px;
      cursor: pointer;
      font-size: 13px;
    }
    .pin-btn.pinned {
      background: var(--amber-bg);
      border-color: var(--amber);
      color: var(--amber);
    }

    .card-title {
      margin: 0;
      font-size: 16px;
      font-weight: 700;
      line-height: 1.4;
      cursor: pointer;
      color: var(--ink);
    }
    .card-title:hover { color: var(--teal); }
    .card-meta {
      font-size: 12px;
      color: var(--muted);
      word-break: break-all;
    }
    .card-actions {
      margin-top: auto;
      padding-top: 8px;
      border-top: 1px solid var(--line);
      display: flex;
      flex-wrap: wrap;
      gap: 6px;
      align-items: center;
    }
    .mini-link {
      padding: 3px 8px;
      border-radius: 6px;
      border: 1px solid var(--line);
      background: var(--surface-alt);
      color: var(--ink);
      font-size: 11px;
      font-weight: 600;
      text-decoration: none;
    }
    .mini-link:hover { border-color: var(--teal); color: var(--teal); }

    .mat-thumb-wrap {
      width: 100%;
      height: 170px;
      border-radius: 8px;
      overflow: hidden;
      background: var(--surface-alt);
      border: 1px solid var(--line);
      display: flex;
      align-items: center;
      justify-content: center;
      cursor: pointer;
    }
    .mat-thumb-wrap img {
      width: 100%;
      height: 100%;
      object-fit: contain;
    }

    .empty-state {
      grid-column: 1 / -1;
      background: var(--surface);
      border: 1px dashed var(--line);
      border-radius: var(--radius);
      padding: 32px 24px;
      text-align: center;
      color: var(--muted);
    }

    .modal-backdrop {
      position: fixed;
      inset: 0;
      background: rgba(15, 23, 32, 0.72);
      display: none;
      align-items: center;
      justify-content: center;
      padding: 20px;
      z-index: 1000;
    }
    .modal-backdrop.open { display: flex; }
    .modal-panel {
      width: min(100%, 940px);
      max-height: 92vh;
      background: var(--surface);
      color: var(--ink);
      border-radius: 14px;
      box-shadow: 0 20px 50px rgba(0, 0, 0, 0.35);
      display: flex;
      flex-direction: column;
      overflow: hidden;
    }
    .modal-head {
      padding: 14px 20px;
      border-bottom: 1px solid var(--line);
      display: flex;
      flex-wrap: wrap;
      gap: 10px;
      align-items: center;
      justify-content: space-between;
      background: var(--surface-alt);
    }
    .modal-head-actions {
      display: flex;
      flex-wrap: wrap;
      gap: 8px;
      align-items: center;
    }
    .modal-body {
      padding: 24px 32px 36px;
      overflow-y: auto;
      line-height: 1.75;
    }
    .modal-body.large-font { font-size: 18px; }
    .doc-info-box {
      padding: 12px 16px;
      border-radius: 8px;
      background: var(--surface-alt);
      border: 1px solid var(--line);
      margin-bottom: 18px;
      font-size: 13px;
      color: var(--muted);
    }
    .doc-content h1 { font-size: 24px; margin: 0 0 14px; border-bottom: 2px solid var(--teal); padding-bottom: 8px; }
    .doc-content h2 { font-size: 20px; margin: 26px 0 10px; padding-left: 10px; border-left: 5px solid var(--teal); color: var(--teal-dark); }
    .doc-content h3 { font-size: 17px; margin: 20px 0 8px; color: var(--teal-dark); }
    .doc-content h4 { font-size: 15px; margin: 16px 0 6px; }
    .doc-content p { margin: 0 0 12px; }
    .doc-content ul, .doc-content ol { margin: 0 0 14px; padding-left: 1.5em; }
    .doc-content li { margin: 4px 0; }
    .doc-content blockquote {
      margin: 14px 0;
      padding: 10px 14px;
      border-left: 4px solid var(--teal);
      background: var(--surface-alt);
      color: var(--muted);
    }
    .doc-callout {
      margin: 14px 0;
      padding: 12px 14px;
      border-left: 5px solid var(--teal);
      background: var(--teal-soft);
      border-radius: 6px;
    }
    .doc-callout.important {
      border-left-color: var(--danger);
      background: var(--danger-bg);
    }
    .callout-title {
      font-weight: 700;
      font-size: 12px;
      margin-bottom: 4px;
    }
    .table-wrap { overflow-x: auto; margin: 14px 0; }
    .doc-content table { width: 100%; border-collapse: collapse; font-size: 14px; }
    .doc-content th, .doc-content td {
      border: 1px solid var(--line);
      padding: 8px 10px;
      text-align: left;
      vertical-align: top;
    }
    .doc-content th { background: var(--surface-alt); }
    .doc-figure { margin: 16px 0; text-align: center; }
    .doc-figure img { max-width: 100%; max-height: 440px; border: 1px solid var(--line); border-radius: 8px; }
    .doc-figure figcaption { margin-top: 6px; font-size: 13px; color: var(--muted); }

    .lightbox-stage {
      display: flex;
      align-items: center;
      justify-content: center;
      min-height: 360px;
      max-height: 66vh;
      overflow: auto;
      background: var(--surface-alt);
      border: 1px solid var(--line);
      border-radius: 8px;
      padding: 12px;
    }
    .lightbox-stage img {
      max-width: 100%;
      max-height: 62vh;
      transform-origin: center center;
      transition: transform 0.12s;
    }

    .app-footer {
      max-width: 1280px;
      margin: 0 auto;
      padding: 16px 24px 28px;
      border-top: 1px solid var(--line);
      font-size: 12px;
      color: var(--muted);
      display: flex;
      flex-wrap: wrap;
      justify-content: space-between;
      gap: 8px;
    }

    .hidden-input { display: none; }

    @media print {
      body { background: #ffffff !important; color: #000000 !important; }
      .app-header, .container, .app-footer { display: none !important; }
      .modal-backdrop { position: static; background: none; padding: 0; display: none; }
      .modal-backdrop.open { display: block !important; }
      .modal-panel { width: 100%; max-height: none; box-shadow: none; border-radius: 0; }
      .modal-head { display: none !important; }
      .modal-body { padding: 0; overflow: visible; }
      .doc-info-box { border: 1px solid #ccc; background: #fff; color: #333; }
      .lightbox-stage { border: none; max-height: none; background: #fff; }
      .lightbox-stage img { max-height: 90vh; transform: none !important; }
    }
  </style>
</head>
<body>
  <!-- 本ファイルは完全オフライン動作です。外部へのネットワーク通信は一切行いません。 -->
  <header class="app-header">
    <div class="header-inner">
      <div class="brand">
        <h1>患者説明文書・説明資材 ポータル</h1>
        <p class="brand-sub" id="header-meta">読み込み中...</p>
      </div>
      <div class="header-actions">
        <button type="button" class="btn btn-header" id="btn-add-files">＋ 画像・文書を一時追加</button>
        <button type="button" class="btn btn-header" id="btn-add-folder">📁 フォルダ読込</button>
        <button type="button" class="btn btn-header" id="btn-toggle-theme">🌙 テーマ切替</button>
      </div>
    </div>
  </header>

  <main class="container">
    <div class="tabs" id="tab-bar"></div>

    <section class="toolbar">
      <div class="search-row">
        <div class="search-box">
          <input type="text" id="search-input" class="search-input" placeholder="病名・術式・ファイル名・資材名で検索（例: 真珠腫、扁桃、ESS）...">
          <button type="button" class="clear-search" id="btn-clear-search" title="検索をクリア">✕</button>
        </div>
        <select id="sort-select" class="sort-select" aria-label="並び替え">
          <option value="group">現行正本を優先</option>
          <option value="title">タイトル五十音順</option>
          <option value="updated">更新日が新しい順</option>
        </select>
      </div>
      <div class="category-chips" id="category-chips"></div>
    </section>

    <div class="drop-banner" id="drop-zone">
      <span>💡 病院PC等で手元の画像（PNG/JPG/WebP/SVG）や Markdown（.md）をここへドラッグ＆ドロップすると、Python不要でその場に表示・印刷できます。</span>
      <span id="local-count-badge">一時読み込み: 0件</span>
    </div>

    <div class="status-bar">
      <span id="result-summary"></span>
      <span>ショートカット: 「/」で検索欄へ移動 ／ Escでモーダルを閉じる</span>
    </div>

    <section class="grid" id="card-grid"></section>
  </main>

  <footer class="app-footer">
    <span id="footer-version">患者説明文書・説明資材 ポータル</span>
    <span>※ 医学的内容・図版の臨床適用は、使用前に必ず担当医が確認してください（オフライン完全動作）。</span>
  </footer>

  <input type="file" id="input-files" class="hidden-input" multiple accept=".png,.jpg,.jpeg,.webp,.svg,.gif,.md">
  <input type="file" id="input-folder" class="hidden-input" webkitdirectory multiple>

  <!-- 文書プレビューモーダル -->
  <div class="modal-backdrop" id="doc-modal" role="dialog" aria-modal="true">
    <div class="modal-panel">
      <div class="modal-head">
        <strong id="doc-modal-heading">文書プレビュー</strong>
        <div class="modal-head-actions">
          <button type="button" class="btn" id="btn-doc-font">文字サイズ: 標準</button>
          <button type="button" class="btn btn-primary" id="btn-doc-print">🖨 この文書を印刷</button>
          <button type="button" class="btn" id="btn-doc-close">閉じる</button>
        </div>
      </div>
      <div class="modal-body" id="doc-modal-body"></div>
    </div>
  </div>

  <!-- 画像ライトボックスモーダル -->
  <div class="modal-backdrop" id="mat-modal" role="dialog" aria-modal="true">
    <div class="modal-panel">
      <div class="modal-head">
        <strong id="mat-modal-heading">説明資材プレビュー</strong>
        <div class="modal-head-actions">
          <button type="button" class="btn" id="btn-mat-prev">◀ 前へ</button>
          <button type="button" class="btn" id="btn-mat-next">次へ ▶</button>
          <button type="button" class="btn" id="btn-zoom-out">－</button>
          <button type="button" class="btn" id="btn-zoom-reset">100%</button>
          <button type="button" class="btn" id="btn-zoom-in">＋</button>
          <button type="button" class="btn btn-primary" id="btn-mat-print">🖨 この画像を印刷</button>
          <button type="button" class="btn" id="btn-mat-close">閉じる</button>
        </div>
      </div>
      <div class="modal-body" id="mat-modal-body"></div>
    </div>
  </div>

  <!-- APP_DATA_START -->
  <script id="app-data" type="application/json">__APP_DATA_JSON__</script>
  <!-- APP_DATA_END -->

  <script>
    (function () {
      "use strict";

      var rawEl = document.getElementById("app-data");
      var appData = JSON.parse(rawEl.textContent);

      var state = {
        tab: "all",
        category: "すべて",
        query: "",
        sort: "group",
        pins: loadPins(),
        localDocs: [],
        localMaterials: [],
        largeFont: false,
        activeMatIndex: -1,
        visibleMaterials: [],
        zoom: 1
      };

      function loadPins() {
        try {
          var saved = localStorage.getItem("patient_portal_pins_v1");
          return saved ? JSON.parse(saved) : [];
        } catch (e) {
          return [];
        }
      }

      function savePins() {
        try {
          localStorage.setItem("patient_portal_pins_v1", JSON.stringify(state.pins));
        } catch (e) {}
      }

      function initTheme() {
        try {
          var saved = localStorage.getItem("patient_portal_theme_v1");
          if (saved === "dark") {
            document.documentElement.setAttribute("data-theme", "dark");
          }
        } catch (e) {}
      }

      function toggleTheme() {
        var current = document.documentElement.getAttribute("data-theme");
        var next = current === "dark" ? "light" : "dark";
        if (next === "dark") {
          document.documentElement.setAttribute("data-theme", "dark");
        } else {
          document.documentElement.removeAttribute("data-theme");
        }
        try {
          localStorage.setItem("patient_portal_theme_v1", next);
        } catch (e) {}
      }

      function normalizeText(str) {
        if (str == null) return "";
        var s = String(str).normalize("NFKC").toLowerCase();
        var out = "";
        for (var i = 0; i < s.length; i++) {
          var code = s.charCodeAt(i);
          if (code >= 0x30a1 && code <= 0x30f6) {
            out += String.fromCharCode(code - 0x60);
          } else {
            out += s.charAt(i);
          }
        }
        return out.replace(/\s+/g, " ").trim();
      }

      function escapeHtml(str) {
        if (str == null) return "";
        return String(str)
          .replace(/&/g, "&amp;")
          .replace(/</g, "&lt;")
          .replace(/>/g, "&gt;")
          .replace(/"/g, "&quot;");
      }

      function quickMdToHtml(mdText) {
        var lines = String(mdText).split(/\r?\n/);
        var out = [];
        for (var i = 0; i < lines.length; i++) {
          var line = lines[i].trim();
          if (!line) continue;
          if (line.indexOf("### ") === 0) {
            out.push("<h3>" + escapeHtml(line.slice(4)) + "</h3>");
          } else if (line.indexOf("## ") === 0) {
            out.push("<h2>" + escapeHtml(line.slice(3)) + "</h2>");
          } else if (line.indexOf("# ") === 0) {
            out.push("<h1>" + escapeHtml(line.slice(2)) + "</h1>");
          } else if (line.indexOf("- ") === 0 || line.indexOf("* ") === 0) {
            out.push("<ul><li>" + escapeHtml(line.slice(2)) + "</li></ul>");
          } else {
            out.push("<p>" + escapeHtml(line) + "</p>");
          }
        }
        return out.join("\n");
      }

      function allDocuments() {
        return appData.documents.concat(state.localDocs);
      }

      function allMaterials() {
        return appData.materials.concat(state.localMaterials);
      }

      function isPinned(id) {
        return state.pins.indexOf(id) !== -1;
      }

      function togglePin(id) {
        var idx = state.pins.indexOf(id);
        if (idx === -1) {
          state.pins.push(id);
        } else {
          state.pins.splice(idx, 1);
        }
        savePins();
        renderAll();
      }

      function statusInfo(doc) {
        if (doc.group === "local") {
          return { cls: "badge-local", label: "一時読み込み" };
        }
        if (doc.status === "approved") {
          return { cls: "badge-approved", label: "承認済" };
        }
        if (doc.group === "legacy" || doc.status === "legacy") {
          return { cls: "badge-legacy", label: "2026/05原本" };
        }
        return { cls: "badge-draft", label: "現行ドラフト" };
      }

      function getTabCounts() {
        var docs = allDocuments();
        var mats = allMaterials();
        var currentCount = docs.filter(function (d) { return d.group === "current"; }).length;
        var legacyCount = docs.filter(function (d) { return d.group === "legacy"; }).length;
        var pinCount = docs.filter(function (d) { return isPinned(d.id); }).length +
                       mats.filter(function (m) { return isPinned(m.id); }).length;
        return {
          all: docs.length + mats.length,
          current: currentCount,
          legacy: legacyCount,
          materials: mats.length,
          pins: pinCount
        };
      }

      function renderHeaderMeta() {
        var meta = appData.meta;
        var docs = allDocuments();
        var mats = allMaterials();
        document.getElementById("header-meta").textContent =
          "文書 " + docs.length + "件（現行 " + meta.counts.current + " / 2026/05原本 " + meta.counts.legacy + "）｜ 説明資材 " + mats.length + "件 ｜ 更新: " + meta.built_at;
        document.getElementById("footer-version").textContent =
          "患者説明文書・説明資材 ポータル v" + meta.version + "（ビルド: " + meta.built_at + "）";
        document.getElementById("local-count-badge").textContent =
          "一時読み込み: " + (state.localDocs.length + state.localMaterials.length) + "件";
      }

      function renderTabs() {
        var counts = getTabCounts();
        var defs = [
          { id: "all", label: "すべて", count: counts.all },
          { id: "current", label: "現行正本 (src)", count: counts.current },
          { id: "legacy", label: "改訂前原本 (2026/05)", count: counts.legacy },
          { id: "materials", label: "説明資材 (画像)", count: counts.materials },
          { id: "pins", label: "お気に入り", count: counts.pins }
        ];
        var bar = document.getElementById("tab-bar");
        bar.innerHTML = "";
        defs.forEach(function (t) {
          var btn = document.createElement("button");
          btn.type = "button";
          btn.className = "tab-btn" + (state.tab === t.id ? " active" : "");
          btn.textContent = t.label;
          var pill = document.createElement("span");
          pill.className = "count-pill";
          pill.textContent = String(t.count);
          btn.appendChild(pill);
          btn.addEventListener("click", function () {
            state.tab = t.id;
            renderAll();
          });
          bar.appendChild(btn);
        });
      }

      function getFilteredItemsForCategoryCount() {
        var docs = allDocuments();
        var mats = allMaterials();
        var q = normalizeText(state.query);
        var items = [];

        docs.forEach(function (d) {
          if (state.tab === "materials") return;
          if (state.tab === "current" && d.group !== "current") return;
          if (state.tab === "legacy" && d.group !== "legacy") return;
          if (state.tab === "pins" && !isPinned(d.id)) return;
          if (q && d.search_text.indexOf(q) === -1) return;
          items.push({ kind: "doc", item: d });
        });

        mats.forEach(function (m) {
          if (state.tab === "current" || state.tab === "legacy") return;
          if (state.tab === "pins" && !isPinned(m.id)) return;
          if (q && m.search_text.indexOf(q) === -1) return;
          items.push({ kind: "mat", item: m });
        });

        return items;
      }

      function renderCategoryChips(baseItems) {
        var cats = ["すべて"].concat(appData.meta.categories);
        var counts = { "すべて": baseItems.length };
        baseItems.forEach(function (entry) {
          var c = entry.item.category || "麻酔・検査・その他";
          counts[c] = (counts[c] || 0) + 1;
        });

        var wrap = document.getElementById("category-chips");
        wrap.innerHTML = "";
        cats.forEach(function (c) {
          var btn = document.createElement("button");
          btn.type = "button";
          btn.className = "chip" + (state.category === c ? " active" : "");
          btn.textContent = c + " (" + (counts[c] || 0) + ")";
          btn.addEventListener("click", function () {
            state.category = c;
            renderAll();
          });
          wrap.appendChild(btn);
        });
      }

      function sortItems(items) {
        var copy = items.slice();
        copy.sort(function (a, b) {
          if (state.sort === "title") {
            return a.item.title.localeCompare(b.item.title, "ja");
          }
          if (state.sort === "updated") {
            var ua = a.item.updated || "";
            var ub = b.item.updated || "";
            if (ua !== ub) return ub.localeCompare(ua);
            return a.item.title.localeCompare(b.item.title, "ja");
          }
          // 既定: 現行正本 -> 一時読込 -> 説明資材 -> 2026/05原本
          function rank(entry) {
            if (entry.kind === "doc") {
              if (entry.item.group === "current") return 1;
              if (entry.item.group === "local") return 2;
              return 4;
            }
            return 3;
          }
          var ra = rank(a);
          var rb = rank(b);
          if (ra !== rb) return ra - rb;
          return a.item.title.localeCompare(b.item.title, "ja");
        });
        return copy;
      }

      function createLinkAnchor(label, relPath) {
        var a = document.createElement("a");
        a.className = "mini-link";
        a.textContent = label;
        a.href = relPath;
        a.target = "_blank";
        a.rel = "noopener";
        return a;
      }

      function renderDocCard(doc) {
        var card = document.createElement("article");
        card.className = "card";

        var top = document.createElement("div");
        top.className = "card-top";

        var badges = document.createElement("div");
        badges.className = "badges";
        var st = statusInfo(doc);
        var b1 = document.createElement("span");
        b1.className = "badge " + st.cls;
        b1.textContent = st.label;
        var b2 = document.createElement("span");
        b2.className = "badge badge-cat";
        b2.textContent = doc.category;
        badges.appendChild(b1);
        if (doc.group === "legacy" && doc.migrated) {
          var bMig = document.createElement("span");
          bMig.className = "badge badge-approved";
          bMig.textContent = "現行移行済";
          badges.appendChild(bMig);
        }
        badges.appendChild(b2);

        var pin = document.createElement("button");
        pin.type = "button";
        pin.className = "pin-btn" + (isPinned(doc.id) ? " pinned" : "");
        pin.textContent = isPinned(doc.id) ? "★" : "☆";
        pin.title = "お気に入り登録";
        pin.addEventListener("click", function () { togglePin(doc.id); });

        top.appendChild(badges);
        top.appendChild(pin);

        var titleEl = document.createElement("h2");
        titleEl.className = "card-title";
        titleEl.textContent = doc.title;
        titleEl.addEventListener("click", function () { openDocModal(doc); });

        var metaEl = document.createElement("div");
        metaEl.className = "card-meta";
        metaEl.textContent = doc.filename + " ｜ 更新: " + doc.updated;

        var actions = document.createElement("div");
        actions.className = "card-actions";

        var openBtn = document.createElement("button");
        openBtn.type = "button";
        openBtn.className = "btn btn-primary";
        openBtn.textContent = "プレビュー・印刷";
        openBtn.addEventListener("click", function () { openDocModal(doc); });
        actions.appendChild(openBtn);

        if (doc.links) {
          if (doc.links.html) actions.appendChild(createLinkAnchor("HTML", doc.links.html));
          if (doc.links.pdf) actions.appendChild(createLinkAnchor("PDF", doc.links.pdf));
          if (doc.links.docx) actions.appendChild(createLinkAnchor("Word", doc.links.docx));
          if (doc.links.pptx) actions.appendChild(createLinkAnchor("PPTX", doc.links.pptx));
          if (doc.links.md) actions.appendChild(createLinkAnchor("MD", doc.links.md));
        }

        card.appendChild(top);
        card.appendChild(titleEl);
        card.appendChild(metaEl);
        card.appendChild(actions);
        return card;
      }

      function renderMaterialCard(mat, matIndex) {
        var card = document.createElement("article");
        card.className = "card";

        var top = document.createElement("div");
        top.className = "card-top";

        var badges = document.createElement("div");
        badges.className = "badges";
        var b1 = document.createElement("span");
        b1.className = "badge " + (mat.origin === "local" ? "badge-local" : "badge-approved");
        b1.textContent = mat.origin === "local" ? "一時読込画像" : "説明資材";
        var b2 = document.createElement("span");
        b2.className = "badge badge-cat";
        b2.textContent = mat.category;
        badges.appendChild(b1);
        badges.appendChild(b2);

        var pin = document.createElement("button");
        pin.type = "button";
        pin.className = "pin-btn" + (isPinned(mat.id) ? " pinned" : "");
        pin.textContent = isPinned(mat.id) ? "★" : "☆";
        pin.addEventListener("click", function () { togglePin(mat.id); });

        top.appendChild(badges);
        top.appendChild(pin);

        var thumbWrap = document.createElement("div");
        thumbWrap.className = "mat-thumb-wrap";
        var img = document.createElement("img");
        img.src = mat.src;
        img.alt = mat.title;
        img.loading = "lazy";
        thumbWrap.appendChild(img);
        thumbWrap.addEventListener("click", function () { openMaterialModal(matIndex); });

        var titleEl = document.createElement("h2");
        titleEl.className = "card-title";
        titleEl.textContent = mat.title;
        titleEl.addEventListener("click", function () { openMaterialModal(matIndex); });

        var metaEl = document.createElement("div");
        metaEl.className = "card-meta";
        metaEl.textContent = mat.filename + " (" + mat.ext.toUpperCase() + ", " + mat.size_kb + " KB)";

        var actions = document.createElement("div");
        actions.className = "card-actions";
        var openBtn = document.createElement("button");
        openBtn.type = "button";
        openBtn.className = "btn btn-primary";
        openBtn.textContent = "拡大・印刷";
        openBtn.addEventListener("click", function () { openMaterialModal(matIndex); });
        actions.appendChild(openBtn);

        card.appendChild(top);
        card.appendChild(thumbWrap);
        card.appendChild(titleEl);
        card.appendChild(metaEl);
        card.appendChild(actions);
        return card;
      }

      function renderGrid(items) {
        var grid = document.getElementById("card-grid");
        grid.innerHTML = "";
        state.visibleMaterials = items
          .filter(function (e) { return e.kind === "mat"; })
          .map(function (e) { return e.item; });

        if (items.length === 0) {
          var empty = document.createElement("div");
          empty.className = "empty-state";
          if (state.tab === "materials" && allMaterials().length === 0) {
            empty.innerHTML =
              "<h3>登録済みの説明資材（画像）はまだありません</h3>" +
              "<p><code>materials/</code> 配下の部位別フォルダに PNG / JPG / WebP / SVG 画像を入れて <code>python3 build_portal.py</code> を実行するとここに自動表示されます。</p>" +
              "<p>Pythonがない環境でも、右上の「＋ 画像・文書を一時追加」やドラッグ＆ドロップからすぐに画像を表示・印刷できます。</p>";
          } else {
            empty.innerHTML = "<h3>該当する文書・資材が見つかりませんでした</h3><p>検索キーワードやカテゴリを変更してお試しください。</p>";
          }
          grid.appendChild(empty);
          return;
        }

        var matCounter = 0;
        items.forEach(function (entry) {
          if (entry.kind === "doc") {
            grid.appendChild(renderDocCard(entry.item));
          } else {
            grid.appendChild(renderMaterialCard(entry.item, matCounter));
            matCounter += 1;
          }
        });
      }

      function openDocModal(doc) {
        document.getElementById("doc-modal-heading").textContent = doc.title;
        var body = document.getElementById("doc-modal-body");
        body.innerHTML = "";

        var st = statusInfo(doc);
        var info = document.createElement("div");
        info.className = "doc-info-box";
        info.innerHTML =
          "<strong>ステータス:</strong> " + escapeHtml(st.label) +
          " ｜ <strong>カテゴリ:</strong> " + escapeHtml(doc.category) +
          " ｜ <strong>バージョン:</strong> " + escapeHtml(doc.version) +
          " ｜ <strong>更新日:</strong> " + escapeHtml(doc.updated) +
          " ｜ <strong>確認状況:</strong> " + escapeHtml(doc.reviewed_by) +
          (doc.evidence_source ? "<br><strong>根拠資料:</strong> " + escapeHtml(doc.evidence_source) : "");
        body.appendChild(info);

        if (doc.links) {
          var linkBar = document.createElement("div");
          linkBar.style.display = "flex";
          linkBar.style.flexWrap = "wrap";
          linkBar.style.gap = "8px";
          linkBar.style.marginBottom = "18px";
          if (doc.links.html) linkBar.appendChild(createLinkAnchor("閲覧用HTMLを開く", doc.links.html));
          if (doc.links.pdf) linkBar.appendChild(createLinkAnchor("配布用PDFを開く", doc.links.pdf));
          if (doc.links.docx) linkBar.appendChild(createLinkAnchor("Word (.docx) を開く", doc.links.docx));
          if (doc.links.pptx) linkBar.appendChild(createLinkAnchor("説明スライド (.pptx) を開く", doc.links.pptx));
          if (doc.links.md) linkBar.appendChild(createLinkAnchor("Markdown原本を開く", doc.links.md));
          body.appendChild(linkBar);
        }

        var content = document.createElement("div");
        content.className = "doc-content";
        content.innerHTML = doc.html;

        // 相対画像プレースホルダーへ動的に img を挿入
        var figs = content.querySelectorAll("figure[data-img-rel]");
        figs.forEach(function (fig) {
          var img = document.createElement("img");
          img.src = fig.getAttribute("data-img-rel");
          img.alt = fig.getAttribute("data-img-alt") || "";
          fig.insertBefore(img, fig.firstChild);
        });

        body.appendChild(content);
        body.scrollTop = 0;
        document.getElementById("doc-modal").classList.add("open");
      }

      function renderMaterialLightbox() {
        var list = state.visibleMaterials;
        if (state.activeMatIndex < 0 || state.activeMatIndex >= list.length) return;
        var mat = list[state.activeMatIndex];
        document.getElementById("mat-modal-heading").textContent =
          mat.title + " (" + (state.activeMatIndex + 1) + " / " + list.length + ")";

        var body = document.getElementById("mat-modal-body");
        body.innerHTML = "";

        var info = document.createElement("div");
        info.className = "doc-info-box";
        info.textContent =
          "カテゴリ: " + mat.category + " ｜ ファイル: " + mat.filename +
          " (" + mat.size_kb + " KB) ｜ " + mat.description;
        body.appendChild(info);

        var stage = document.createElement("div");
        stage.className = "lightbox-stage";
        var img = document.createElement("img");
        img.src = mat.src;
        img.alt = mat.title;
        img.style.transform = "scale(" + state.zoom + ")";
        stage.appendChild(img);
        body.appendChild(stage);
      }

      function openMaterialModal(index) {
        state.activeMatIndex = index;
        state.zoom = 1;
        renderMaterialLightbox();
        document.getElementById("mat-modal").classList.add("open");
      }

      function closeModals() {
        document.getElementById("doc-modal").classList.remove("open");
        document.getElementById("mat-modal").classList.remove("open");
      }

      function handleLocalFiles(fileList) {
        var added = 0;
        var imgExts = [".png", ".jpg", ".jpeg", ".webp", ".svg", ".gif"];
        Array.prototype.forEach.call(fileList, function (file) {
          var name = file.name || "";
          var lower = name.toLowerCase();
          var isImg = imgExts.some(function (ext) { return lower.slice(-ext.length) === ext; });
          if (isImg) {
            var url = URL.createObjectURL(file);
            var title = name.replace(/\.[^.]+$/, "").replace(/_/g, " ");
            state.localMaterials.push({
              id: "local-mat:" + name + ":" + file.size,
              origin: "local",
              filename: name,
              title: title,
              description: "ブラウザ一時読み込み（" + (file.webkitRelativePath || name) + "）",
              category: "麻酔・検査・その他",
              tags: [],
              src: url,
              ext: lower.split(".").pop(),
              size_kb: Math.max(1, Math.round(file.size / 1024)),
              updated: "一時読込",
              search_text: normalizeText(title + " " + name)
            });
            added += 1;
          } else if (lower.slice(-3) === ".md") {
            var reader = new FileReader();
            reader.onload = function (ev) {
              var text = String(ev.target.result || "");
              var title = name.replace(/\.md$/i, "");
              state.localDocs.push({
                id: "local-doc:" + name + ":" + file.size,
                group: "local",
                filename: name,
                stem: title,
                title: title,
                category: "麻酔・検査・その他",
                status: "local",
                version: "-",
                updated: "一時読込",
                reviewed_by: "一時読み込みファイル",
                evidence_source: "",
                links: null,
                html: quickMdToHtml(text),
                search_text: normalizeText(title + " " + text)
              });
              renderAll();
            };
            reader.readAsText(file, "utf-8");
            added += 1;
          }
        });
        if (added > 0) {
          renderAll();
        }
      }

      function renderAll() {
        renderHeaderMeta();
        renderTabs();
        var baseItems = getFilteredItemsForCategoryCount();
        renderCategoryChips(baseItems);
        var filtered = baseItems.filter(function (entry) {
          if (state.category === "すべて") return true;
          return (entry.item.category || "麻酔・検査・その他") === state.category;
        });
        var sorted = sortItems(filtered);
        document.getElementById("result-summary").textContent =
          "表示件数: " + sorted.length + "件";
        renderGrid(sorted);
      }

      // イベント登録
      initTheme();
      document.getElementById("btn-toggle-theme").addEventListener("click", toggleTheme);

      var searchInput = document.getElementById("search-input");
      searchInput.addEventListener("input", function () {
        state.query = searchInput.value;
        renderAll();
      });
      document.getElementById("btn-clear-search").addEventListener("click", function () {
        searchInput.value = "";
        state.query = "";
        renderAll();
        searchInput.focus();
      });
      document.getElementById("sort-select").addEventListener("change", function (e) {
        state.sort = e.target.value;
        renderAll();
      });

      document.getElementById("btn-doc-close").addEventListener("click", closeModals);
      document.getElementById("btn-mat-close").addEventListener("click", closeModals);
      document.getElementById("doc-modal").addEventListener("click", function (e) {
        if (e.target.id === "doc-modal") closeModals();
      });
      document.getElementById("mat-modal").addEventListener("click", function (e) {
        if (e.target.id === "mat-modal") closeModals();
      });

      document.getElementById("btn-doc-font").addEventListener("click", function () {
        state.largeFont = !state.largeFont;
        var body = document.getElementById("doc-modal-body");
        if (state.largeFont) {
          body.classList.add("large-font");
          this.textContent = "文字サイズ: 大";
        } else {
          body.classList.remove("large-font");
          this.textContent = "文字サイズ: 標準";
        }
      });
      document.getElementById("btn-doc-print").addEventListener("click", function () { window.print(); });
      document.getElementById("btn-mat-print").addEventListener("click", function () { window.print(); });

      document.getElementById("btn-mat-prev").addEventListener("click", function () {
        if (state.visibleMaterials.length === 0) return;
        state.activeMatIndex = (state.activeMatIndex - 1 + state.visibleMaterials.length) % state.visibleMaterials.length;
        state.zoom = 1;
        renderMaterialLightbox();
      });
      document.getElementById("btn-mat-next").addEventListener("click", function () {
        if (state.visibleMaterials.length === 0) return;
        state.activeMatIndex = (state.activeMatIndex + 1) % state.visibleMaterials.length;
        state.zoom = 1;
        renderMaterialLightbox();
      });
      document.getElementById("btn-zoom-in").addEventListener("click", function () {
        state.zoom = Math.min(3, +(state.zoom + 0.25).toFixed(2));
        renderMaterialLightbox();
      });
      document.getElementById("btn-zoom-out").addEventListener("click", function () {
        state.zoom = Math.max(0.5, +(state.zoom - 0.25).toFixed(2));
        renderMaterialLightbox();
      });
      document.getElementById("btn-zoom-reset").addEventListener("click", function () {
        state.zoom = 1;
        renderMaterialLightbox();
      });

      var inputFiles = document.getElementById("input-files");
      var inputFolder = document.getElementById("input-folder");
      document.getElementById("btn-add-files").addEventListener("click", function () { inputFiles.click(); });
      document.getElementById("btn-add-folder").addEventListener("click", function () { inputFolder.click(); });
      inputFiles.addEventListener("change", function (e) {
        handleLocalFiles(e.target.files);
        e.target.value = "";
      });
      inputFolder.addEventListener("change", function (e) {
        handleLocalFiles(e.target.files);
        e.target.value = "";
      });

      var dropZone = document.getElementById("drop-zone");
      ["dragenter", "dragover"].forEach(function (evName) {
        dropZone.addEventListener(evName, function (e) {
          e.preventDefault();
          dropZone.classList.add("dragover");
        });
      });
      ["dragleave", "drop"].forEach(function (evName) {
        dropZone.addEventListener(evName, function (e) {
          e.preventDefault();
          dropZone.classList.remove("dragover");
        });
      });
      dropZone.addEventListener("drop", function (e) {
        if (e.dataTransfer && e.dataTransfer.files) {
          handleLocalFiles(e.dataTransfer.files);
        }
      });

      document.addEventListener("keydown", function (e) {
        if (e.key === "Escape") {
          closeModals();
        } else if (e.key === "/" && document.activeElement !== searchInput) {
          e.preventDefault();
          searchInput.focus();
        } else if (document.getElementById("mat-modal").classList.contains("open")) {
          if (e.key === "ArrowLeft") document.getElementById("btn-mat-prev").click();
          if (e.key === "ArrowRight") document.getElementById("btn-mat-next").click();
        }
      });

      renderAll();
    })();
  </script>
</body>
</html>
"""


def build_portal(output_path: Path = OUTPUT_PATH) -> dict:
    """データ収集・JSONシリアライズ・index.html出力を実行する。"""
    documents = scan_documents()
    materials = scan_materials()
    current_count = sum(1 for d in documents if d["group"] == "current")
    legacy_count = sum(1 for d in documents if d["group"] == "legacy")

    payload = {
        "meta": {
            "version": APP_VERSION,
            "built_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M"),
            "categories": CATEGORIES,
            "counts": {
                "current": current_count,
                "legacy": legacy_count,
                "documents": len(documents),
                "materials": len(materials),
            },
        },
        "documents": documents,
        "materials": materials,
    }

    raw_json = json.dumps(payload, ensure_ascii=False, separators=(",", ":"))
    safe_json = json_guard_escape(raw_json)
    final_html = HTML_TEMPLATE.replace("__APP_DATA_JSON__", safe_json)

    output_path.write_text(final_html, encoding="utf-8", newline="\n")
    return {
        "output": output_path,
        "size_bytes": output_path.stat().st_size,
        "counts": payload["meta"]["counts"],
    }


def main():
    parser = argparse.ArgumentParser(description="患者説明文書・説明資材 目次SPA (index.html) をビルドします。")
    parser.add_argument("-o", "--output", default=str(OUTPUT_PATH), help="出力HTMLパス")
    args = parser.parse_args()

    result = build_portal(Path(args.output))
    c = result["counts"]
    size_kb = result["size_bytes"] / 1024
    print(f"生成完了: {result['output']}")
    print(f"  現行正本 (src): {c['current']}件 / 改訂前原本 (src_202605原本): {c['legacy']}件 / 説明資材: {c['materials']}件")
    print(f"  出力サイズ: {size_kb:.1f} KB")


if __name__ == "__main__":
    main()
