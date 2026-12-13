#!/usr/bin/env python3
"""
Render a printed slide cue sheet from a YAML file.

    python scripts/cue_sheet.py examples/donkey-and-sheep/cues.yaml

Writes a print-ready HTML and PDF (Letter) next to the manifest. The sheet is
for the operator, not the room: paper colours, no dark backgrounds, one row
per slide, cues written as the words to listen for.

Schema: see examples/donkey-and-sheep/cues.yaml.
"""

import argparse
import os
import subprocess

CHROME = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"
TYPE_COLOURS = {"IMAGE", "CLOSING"}

CSS = """
  @page { size: letter; margin: 0.5in 0.55in 0.45in; }
  * { box-sizing: border-box; }
  html, body { margin: 0; padding: 0; }
  body {
    font-family: Verdana, Arial, sans-serif;
    color: #16130f;
    font-size: 10.6pt;
    line-height: 1.25;
    -webkit-print-color-adjust: exact;
    print-color-adjust: exact;
  }
  .head { border-bottom: 2pt solid #b08a4a; padding-bottom: 6pt; margin-bottom: 8pt; }
  .kicker { font-size: 7.6pt; letter-spacing: .16em; text-transform: uppercase; color: #8a6a30; font-weight: 700; }
  h1 { font-size: 19pt; margin: 3pt 0 1pt; letter-spacing: -.01em; }
  .sub { font-size: 10.2pt; color: #4a4238; }
  .meta { float: right; text-align: right; font-size: 8.6pt; color: #4a4238; line-height: 1.6; }
  .meta b { color: #16130f; }

  .preflight {
    border-left: 2.5pt solid #b08a4a; background: #f7f3ea;
    padding: 5pt 8pt; font-size: 8.8pt; color: #3a332a; margin-bottom: 8pt;
  }

  table { width: 100%; border-collapse: collapse; margin-top: 2pt; }
  th {
    font-size: 7.2pt; letter-spacing: .13em; text-transform: uppercase; color: #6b5c46;
    text-align: left; padding: 0 7pt 3pt; border-bottom: .8pt solid #d8cfbf; font-weight: 700;
  }
  td { padding: 7pt 7pt; border-bottom: .5pt solid #e7e0d4; vertical-align: top; }
  tr { page-break-inside: avoid; }
  .num { width: 30pt; font-weight: 700; font-size: 13pt; }
  .kind { width: 66pt; font-size: 7.3pt; letter-spacing: .1em; font-weight: 700; color: #8a6a30; padding-top: 7pt; }
  .kind.warm { color: #7a3f1d; }
  .label { width: 196pt; font-weight: 700; font-size: 10.6pt; }
  .cue { color: #332c22; font-size: 10.2pt; }
  .cue b { color: #16130f; }

  .band td {
    background: #f3eee4; border-bottom: .8pt solid #d8cfbf;
    font-size: 8pt; letter-spacing: .16em; text-transform: uppercase;
    color: #6b5c46; font-weight: 700; padding: 4pt 7pt;
  }
  .band.first td { border-top: .8pt solid #d8cfbf; }

  .pagebreak { page-break-after: always; height: 0; }

  .boxes { display: flex; gap: 10pt; margin-top: 12pt; }
  .box { flex: 1; border: .8pt solid #d8cfbf; border-top: 2pt solid #b08a4a; padding: 7pt 9pt; }
  .box h3 { margin: 0 0 4pt; font-size: 7.4pt; letter-spacing: .14em; text-transform: uppercase; color: #8a6a30; }
  .box ul { margin: 0; padding-left: 11pt; }
  .box li { margin: 0 0 2.5pt; font-size: 9pt; }

  .foot { margin-top: 9pt; padding-top: 5pt; border-top: .8pt solid #d8cfbf;
          font-size: 7.4pt; color: #6b5c46; display: flex; justify-content: space-between; }
  .cont { font-size: 7.6pt; letter-spacing: .16em; text-transform: uppercase; color: #8a6a30; font-weight: 700; margin: 0 0 6pt; }
"""

HEAD = """<thead><tr><th>#</th><th>Type</th><th>On screen</th><th>Cue / action</th></tr></thead>"""


def row(slide):
    kind = str(slide["type"])
    cls = "kind warm" if kind in TYPE_COLOURS else "kind"
    return (f'<tr><td class="num">{slide["n"]}</td>'
            f'<td class="{cls}">{kind}</td>'
            f'<td class="label">{slide["label"]}</td>'
            f'<td class="cue">{slide["cue"]}</td></tr>')


def build_html(data):
    meta = "".join(f"{k} <b>{v}</b><br>" for k, v in data["meta"].items())
    pre = data.get("preflight") or {}
    pre_html = ""
    if pre:
        items = " &nbsp;&middot;&nbsp; ".join(pre.get("items", []))
        pre_html = (f'<div class="preflight"><b>{pre.get("lead", "Before you start")}</b>'
                    f' &nbsp; {items}</div>')

    # group sections by printed page
    pages = []
    for sec in data["sections"]:
        if not pages or pages[-1]["page"] != sec.get("page", 1):
            pages.append({"page": sec.get("page", 1), "sections": []})
        pages[-1]["sections"].append(sec)

    boxes_html = ""
    if data.get("boxes"):
        boxes = "".join(
            f'<div class="box"><h3>{b["title"]}</h3><ul>'
            + "".join(f"<li>{i}</li>" for i in b["items"]) + "</ul></div>"
            for b in data["boxes"])
        boxes_html = f'<div class="boxes">{boxes}</div>'

    body = []
    for i, page in enumerate(pages):
        if i == 0:
            body.append(f'<div class="head"><div class="meta">{meta}</div>'
                        f'<div class="kicker">{data.get("kicker", "Front of House &middot; Operator")}</div>'
                        f'<h1>{data["title"]}</h1>'
                        f'<div class="sub">{data.get("subtitle", "")}</div></div>')
            body.append(pre_html)
        else:
            first = page["sections"][0]["slides"][0]["n"]
            last = page["sections"][-1]["slides"][-1]["n"]
            body.append('<div class="pagebreak"></div>')
            body.append(f'<div class="cont">Slide Cue Sheet &mdash; continued '
                        f'&nbsp;&middot;&nbsp; slides {first}&ndash;{last}</div>')

        body.append('<table>' + HEAD + '<tbody>')
        for j, sec in enumerate(page["sections"]):
            cls = "band first" if j == 0 and i > 0 else "band"
            body.append(f'<tr class="{cls}"><td colspan="4">{sec["name"]}</td></tr>')
            body.extend(row(s) for s in sec["slides"])
        body.append('</tbody></table>')
        if i == len(pages) - 1 and boxes_html:
            body.append(boxes_html)
        foot = data.get("footer") or {}
        body.append(f'<div class="foot"><span>{foot.get("left", "")}</span>'
                    f'<span>Page {i + 1} of {len(pages)}'
                    f' &nbsp;&middot;&nbsp; Operator: ______________________</span></div>')

    return ("<!DOCTYPE html><html lang=\"en\"><head><meta charset=\"utf-8\">"
            f"<title>{data['title']}</title><style>{CSS}</style></head><body>"
            + "\n".join(body) + "</body></html>")


def render(path):
    import yaml

    with open(path) as f:
        data = yaml.safe_load(f)

    base = os.path.dirname(os.path.abspath(path))
    stem = data.get("output") or os.path.splitext(os.path.basename(path))[0]
    out_html = os.path.join(base, stem + ".html")
    out_pdf = os.path.join(base, stem + ".pdf")

    with open(out_html, "w") as f:
        f.write(build_html(data))

    subprocess.run([CHROME, "--headless", "--disable-gpu", "--no-pdf-header-footer",
                    f"--print-to-pdf={out_pdf}", "file://" + out_html],
                   check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    print("wrote", out_html)
    print("wrote", out_pdf)


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("cues")
    render(ap.parse_args().cues)
