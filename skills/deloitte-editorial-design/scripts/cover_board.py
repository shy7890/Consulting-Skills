"""Build an offline cover comparison from one or more independent images."""

import argparse
import base64
from hashlib import sha256
from html import escape
import json
from pathlib import Path


CSS = """
* { box-sizing: border-box }
body { margin: 0; color: #161616; font: 15px/1.4 Arial, "Hiragino Sans GB", "Microsoft YaHei", sans-serif }
main { width: min(94%, 1420px); margin: clamp(20px, 4vw, 60px) auto }
header, h2, .bar { display: flex; align-items: center; gap: 14px }
header, .bar { justify-content: space-between }
header { padding-bottom: 16px; margin-bottom: 26px; border-bottom: 1px solid #ccc }
h1, h2 { margin: 0; font-size: clamp(21px, 2vw, 30px) }
h2 { margin-bottom: 10px; font-size: 17px; font-variant-numeric: tabular-nums }
small { color: #595959; font-size: 14px; font-weight: 400 }
.grid { display: grid; grid-template-columns: repeat(var(--cols), minmax(0, 1fr)); gap: 32px 2.5vw }
section { min-width: 0 }
h2 small { overflow-wrap: anywhere }
.grid:has(> section:only-child) { grid-template-columns: minmax(0, 1fr); max-width: 500px; margin: auto }
button { font: inherit; padding: 0; color: inherit; background: none; border: 0; cursor: pointer }
button:focus-visible { outline: 2px solid black; outline-offset: 4px }
.proof, .sheet { display: block; width: 100%; min-width: 0; cursor: zoom-in }
.sheet { position: relative; container-type: inline-size; background: #e9e9e9; text-align: left }
.sheet::before { content: ""; position: absolute; inset: 0; background: center / cover no-repeat }
.paper { aspect-ratio: 612 / 792 }
.title { position: absolute; inset: 3.5% 6% auto; font-size: 4.9cqw; line-height: 1.23;
         white-space: pre-line; text-wrap: balance; overflow-wrap: anywhere; color: #080808 }
[popover] { margin: auto; padding: 0; border: 0; max-height: 98dvh; color: inherit }
[popover]::backdrop { background: rgb(0 0 0 / 74%) }
[popover] .sheet { cursor: auto }
.bar { padding: 0 16px; height: 48px }
.bar button { height: 44px; min-width: 44px; text-align: right }
.large-paper { width: min(94vw, calc((96dvh - 48px) * 612 / 792)) }
@media (hover: hover) and (pointer: fine) {
  .proof:hover { outline: 1px solid #666; outline-offset: 3px }
  .bar button:hover { text-decoration: underline }
}
@media (max-width: 960px) {
  .grid { grid-template-columns: 1fr 1fr }
}
@media (max-width: 640px) {
  h2 { flex-wrap: wrap; gap: 4px 10px; font-size: 15px }
  header small { font-size: 12px }
}
@media (max-width: 420px) {
  .grid { row-gap: 20px }
  h2 small { font-size: 12px }
}
"""


def image_rule(file, selector, seen):
    data = file.read_bytes()
    if data.startswith(b"\x89PNG\r\n\x1a\n") and data.endswith(b"IEND\xaeB`\x82"):
        mime = "png"
    elif data.startswith(b"\xff\xd8\xff") and data.endswith(b"\xff\xd9"):
        mime = "jpeg"
    else:
        raise ValueError(f"请提供完整的 PNG 或 JPEG 文件：{file.name}")
    digest = sha256(data).digest()
    if digest in seen:
        raise ValueError(f"图片重复：{file.name} 与 {seen[digest]}")
    seen[digest] = file.name
    encoded = base64.b64encode(data).decode("ascii")
    return f"{selector}::before {{ background-image: url(data:image/{mime};base64,{encoded}) }}"


def proof(code, title):
    label = f"{code} 竖版"
    target = f"{code}-paper"
    sheet = f'<span class="sheet paper"><strong class="title">{title}</strong></span>'
    return f"""
    <button class="proof" popovertarget="{target}" aria-label="放大 {label}">{sheet}</button>
    <div popover id="{target}" class="large-paper" role="dialog" aria-label="{label}">
      <div class="bar"><strong>{label}</strong>
        <button popovertarget="{target}" popovertargetaction="hide" autofocus>关闭</button>
      </div>{sheet}
    </div>"""


def field(obj, name):
    value = obj.get(name) if isinstance(obj, dict) else None
    if not isinstance(value, str) or not value.strip():
        raise ValueError(f"请填写 {name}")
    return value.strip()


def candidate_id(index):
    """One-based A … Z, AA …, without a fixed limit on the number of concepts."""
    code = ""
    while index:
        index, digit = divmod(index - 1, 26)
        code = chr(65 + digit) + code
    return code


def render(manifest):
    config = json.loads(manifest.read_text(encoding="utf-8-sig"))
    title = escape(field(config, "title").replace("\r\n", "\n"))
    number = config.get("round")
    if type(number) is not int or number < 1:
        raise ValueError("round 应为正整数")
    if config.get("layout", "portrait") != "portrait":
        raise ValueError("竖版报告只支持 portrait 画幅")
    items = config.get("candidates")
    if not isinstance(items, list) or not items:
        raise ValueError("每轮至少提供一张候选图")
    ids = [candidate_id(n) for n in range(1, len(items) + 1)]
    by_id = {field(item, "id"): item for item in items}
    if by_id.keys() != set(ids):
        raise ValueError("候选编号从 A 开始连续填写，不可跳号或重复")
    columns = 3 if len(items) in (5, 6) else min(4, len(items))

    rules, sections, seen = [CSS], [], {}
    for letter in ids:
        item = by_id[letter]
        code = f"R{number}-{letter}"
        file = manifest.parent / field(item, "image")
        rules.append(image_rule(file, f".{code} .sheet", seen))
        if set(item) - {"id", "image", "name"}:
            raise ValueError("每个候选仅接受 id、image 和 name")
        name = escape(field(item, "name")) if "name" in item else ""
        views = proof(code, title)
        sections.append(f'<section class="{code}"><h2>{code}<small>{name}</small></h2>{views}</section>')

    return f"""<!doctype html>
<html lang="zh-CN"><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; img-src data:; style-src 'unsafe-inline'">
<title>第 {number} 轮 · {title}</title>
<style>{''.join(rules)}</style>
<main>
<header><h1>封面比选 · 第 {number} 轮</h1><small>{len(items)} 款 · 点击放大</small></header>
<div class="grid" style="--cols:{columns}">{''.join(sections)}</div>
</main></html>"""


def main():
    parser = argparse.ArgumentParser(description="将本轮封面方案排入一份离线 HTML 校样。")
    parser.add_argument("manifest", type=Path, help="本轮 JSON")
    parser.add_argument("output", type=Path, help="新建 HTML 文件")
    args = parser.parse_args()
    try:
        if args.output.suffix.lower() != ".html":
            raise ValueError("输出应为 .html 文件")
        page = render(args.manifest)
        with args.output.open("x", encoding="utf-8") as handle:
            handle.write(page)
    except FileExistsError:
        parser.error(f"拒绝覆盖已有文件：{args.output}")
    except (ValueError, OSError) as exc:
        parser.error(str(exc))


if __name__ == "__main__":
    main()
