# -*- coding: utf-8 -*-
"""从同目录下唯一 .docx 生成 index.html，保留原文与换行，仅做 HTML 转义。"""
import html
from pathlib import Path

from docx import Document

root = Path(__file__).resolve().parent
docx_path = next(root.glob("*.docx"))
doc = Document(docx_path)

CSS = """
    :root {
      --bg: #0f1419;
      --text: #e8eef4;
      --border: #2d3a4d;
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      font-family: "PingFang SC", "Microsoft YaHei", "Hiragino Sans GB", "WenQuanYi Micro Hei", sans-serif;
      font-size: 16px;
      line-height: 1.75;
      color: var(--text);
      background: var(--bg);
      min-height: 100vh;
    }
    .wrap {
      max-width: 900px;
      margin: 0 auto;
      padding: 2rem 1.25rem 4rem;
    }
    article p {
      margin: 0 0 0.85rem;
      white-space: normal;
      word-break: break-word;
    }
    article p:last-child { margin-bottom: 0; }
    a {
      color: #7eb8da;
      word-break: break-all;
    }
""".strip()

blocks = []
started = False
for para in doc.paragraphs:
    t = para.text
    if not t and not started:
        continue
    started = True
    if not t:
        blocks.append("    <p><br /></p>")
        continue
    lines = t.split("\n")
    esc = [html.escape(line) for line in lines]
    inner = "<br />\n".join(esc)
    blocks.append(f"    <p>{inner}</p>")

body = "\n".join(blocks)

title = "用户隐私协议"
for para in doc.paragraphs:
    s = para.text.strip()
    if s:
        title = s.split("\n")[0][:120]
        break

out = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <meta name="description" content="{html.escape(title)}" />
  <title>{html.escape(title)}</title>
  <style>
{CSS}
  </style>
</head>
<body>
  <div class="wrap">
    <article>
{body}
    </article>
  </div>
</body>
</html>
"""

(root / "index.html").write_text(out, encoding="utf-8")
print("OK", docx_path.name, "paras", len(doc.paragraphs))
