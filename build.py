# -*- coding: utf-8 -*-
"""Build a single self-contained quotation page from the RFQ workbook."""
import html
import zipfile
from io import BytesIO
from pathlib import Path
from xml.etree import ElementTree as ET

from PIL import Image

ROOT = Path(__file__).resolve().parent
XLSX = Path(r"c:\Users\Den\Desktop\Intergasservice_Fittings_RFQ_70_Photos_Only(4).xlsx")
IMG_DIR = ROOT / "images"
NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


def shared_strings(z):
    root = ET.fromstring(z.read("xl/sharedStrings.xml"))
    out = []
    for si in root.findall("m:si", NS):
        out.append("".join(t.text or "" for t in si.findall(".//m:t", NS)))
    return out


def cell_map(z, strings):
    sheet = ET.fromstring(z.read("xl/worksheets/sheet1.xml"))
    data = {}
    for c in sheet.findall("m:sheetData/m:row/m:c", NS):
        ref = c.attrib.get("r")
        v = c.find("m:v", NS)
        if v is None or v.text is None:
            continue
        val = v.text
        if c.attrib.get("t") == "s":
            val = strings[int(val)]
        data[ref] = val
    return data


def items_from_sheet(data, z):
    # Visible sheet: pairs every 6 rows. Photos follow the same left/right order.
    rels = ET.fromstring(z.read("xl/drawings/_rels/drawing1.xml.rels"))
    rid_to_file = {rel.attrib["Id"]: rel.attrib["Target"].split("/")[-1] for rel in rels}
    dns = {
        "xdr": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
        "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    }
    embed = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed"
    pics = []
    drawing = ET.fromstring(z.read("xl/drawings/drawing1.xml"))
    for anc in drawing:
        pos = anc.find("xdr:pos", dns)
        blip = anc.find(".//a:blip", dns)
        pics.append((int(pos.attrib["y"]), int(pos.attrib["x"]), rid_to_file[blip.attrib[embed]]))
    pics.sort(key=lambda p: (p[0], p[1]))

    rows = []
    for row in range(3, 208, 6):
        left_no = data.get(f"A{row}", "")
        right_no = data.get(f"D{row}", "")
        left_name = data.get(f"A{row + 4}", "")
        right_name = data.get(f"D{row + 4}", "")
        rows.append((left_no, left_name))
        rows.append((right_no, right_name))
    if len(rows) != len(pics):
        raise SystemExit(f"item/photo mismatch: {len(rows)} vs {len(pics)}")
    items = []
    for (number, name), (_, _, media) in zip(rows, pics):
        num = number.replace("No.", "").strip()
        items.append({"no": num, "label": number.strip(), "name": name.strip(), "media": media})
    return items


def save_jpeg(raw, dest):
    im = Image.open(BytesIO(raw))
    if im.mode in ("RGBA", "LA") or (im.mode == "P" and "transparency" in im.info):
        im = im.convert("RGBA")
        bg = Image.new("RGB", im.size, (255, 255, 255))
        bg.paste(im, mask=im.split()[-1])
        im = bg
    else:
        im = im.convert("RGB")
    im.thumbnail((900, 900), Image.Resampling.LANCZOS)
    im.save(dest, "JPEG", quality=82, optimize=True)


def render(items):
    cards = []
    for item in items:
        no = html.escape(item["no"])
        name = html.escape(item["name"])
        src = f"images/no-{no}.jpg"
        cards.append(
            f"""<article class="card">
        <p class="num">No. {no}</p>
        <div class="photo"><img src="{src}" alt="{name}"></div>
        <h2>{name}</h2>
        <div class="price">
          <p class="price-label">UNIT PRICE · USD / PC<span>单价 · 美元 / 件</span></p>
          <label class="price-box">
            <span>USD</span>
            <input name="price-{no}" data-no="{no}" inputmode="decimal" autocomplete="off" enterkeyhint="next">
          </label>
        </div>
      </article>"""
        )
    body = "\n".join(cards)
    return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta name="renderer" content="webkit">
<meta name="format-detection" content="telephone=no">
<title>Fittings — Price Quotation · 配件报价单</title>
<style>
  :root {{
    --ink: #1a2330;
    --muted: #5c6b7a;
    --line: #e4e8ee;
    --paper: #f3f5f8;
    --navy: #16324f;
    --brass: #a9782c;
    --price: #fff8ec;
  }}
  * {{ box-sizing: border-box; }}
  html, body {{ margin: 0; padding: 0; overflow-x: hidden; }}
  body {{
    font-family: "Microsoft YaHei", "PingFang SC", "Hiragino Sans GB", "Noto Sans CJK SC", "Segoe UI", Arial, sans-serif;
    color: var(--ink);
    background: var(--paper);
    line-height: 1.45;
  }}
  .sheet {{
    max-width: 1120px;
    margin: 0 auto;
    padding: 28px 20px 64px;
  }}
  header.top {{
    background: var(--navy);
    color: #fff;
    border-radius: 16px;
    padding: 28px 32px 26px;
  }}
  .brand {{
    margin: 0;
    letter-spacing: 0.14em;
    font-size: 13px;
    font-weight: 700;
    color: #f0d7a4;
  }}
  h1 {{
    margin: 10px 0 0;
    font-size: 32px;
    font-weight: 700;
    letter-spacing: -0.02em;
    line-height: 1.15;
  }}
  .zh-title {{
    margin: 6px 0 0;
    font-size: 22px;
    font-weight: 600;
  }}
  .lead {{
    margin: 16px 0 0;
    max-width: 46rem;
    color: #d5e0ea;
    font-size: 16px;
  }}
  .meta {{
    margin: 14px 0 0;
    color: #f0d7a4;
    font-size: 14px;
    font-weight: 600;
  }}
  .grid {{
    display: grid;
    grid-template-columns: repeat(2, minmax(0, 1fr));
    gap: 16px;
    margin-top: 18px;
    min-width: 0;
  }}
  .card {{
    background: #fff;
    border: 1px solid var(--line);
    border-radius: 14px;
    padding: 14px 14px 16px;
    display: flex;
    flex-direction: column;
    min-height: 100%;
    min-width: 0;
  }}
  .num {{
    margin: 0;
    font-size: 13px;
    font-weight: 700;
    letter-spacing: 0.08em;
    color: var(--navy);
  }}
  .photo {{
    margin-top: 8px;
    background: #fff;
    border: 1px solid var(--line);
    border-radius: 10px;
    height: 230px;
    display: flex;
    align-items: center;
    justify-content: center;
  }}
  .photo img {{
    width: 100%;
    height: 210px;
    object-fit: contain;
  }}
  h2 {{
    margin: 12px 0 0;
    font-size: 16px;
    font-weight: 600;
    line-height: 1.35;
    flex: 1;
    overflow-wrap: anywhere;
  }}
  .price {{
    margin-top: 14px;
    background: var(--price);
    border: 1px dashed #e0c48a;
    border-radius: 12px;
    padding: 12px 12px 14px;
  }}
  .price-label {{
    margin: 0;
    font-size: 12px;
    font-weight: 700;
    letter-spacing: 0.04em;
    color: var(--brass);
  }}
  .price-label span {{
    display: block;
    margin-top: 2px;
    letter-spacing: 0;
    font-size: 14px;
  }}
  .price-box {{
    margin-top: 8px;
    display: flex;
    align-items: center;
    gap: 10px;
    background: #fff;
    border: 1px solid #ead7b0;
    border-radius: 10px;
    min-height: 64px;
    padding: 0 14px;
  }}
  .price-box span {{
    font-weight: 700;
    color: var(--muted);
    font-size: 14px;
  }}
  .price-box input {{
    flex: 1 1 auto;
    width: 100%;
    border: 0;
    outline: 0;
    background: transparent;
    font: 700 28px/1.2 "Microsoft YaHei", "Segoe UI", Arial, sans-serif;
    color: var(--ink);
    min-width: 0;
    max-width: 100%;
    height: 56px;
  }}
  .save-row {{
    margin: 16px 0 0;
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    gap: 12px;
  }}
  .save-row button {{
    appearance: none;
    border: 0;
    background: #f0d7a4;
    color: var(--navy);
    font: 700 15px/1.2 "Microsoft YaHei", "Segoe UI", Arial, sans-serif;
    padding: 12px 16px;
    border-radius: 10px;
    cursor: pointer;
  }}
  .save-state {{
    color: #d5e0ea;
    font-size: 14px;
  }}
  .foot {{
    margin: 22px 0 0;
    color: var(--muted);
    font-size: 14px;
  }}
  @media (max-width: 800px) {{
    .sheet {{ padding: 12px 12px 40px; }}
    header.top {{ padding: 22px 18px; border-radius: 12px; }}
    h1 {{ font-size: 26px; }}
    .grid {{ grid-template-columns: minmax(0, 1fr); }}
    .photo {{ height: 210px; }}
  }}
  @media print {{
    body {{ background: #fff; }}
    header.top {{ background: #fff; color: #000; border: 1px solid #ccc; }}
    .brand, .meta, .lead {{ color: #222; }}
    .grid {{ gap: 8px; }}
    .card {{ break-inside: avoid; }}
    .price-box input {{ border-bottom: 1px solid #999; }}
    .save-row {{ display: none; }}
  }}
</style>
</head>
<body>
  <div class="sheet">
    <header class="top">
      <p class="brand">ИНТЕРГАЗСЕРВИС · INTERGASSERVICE</p>
      <h1>Fittings — Price Quotation</h1>
      <p class="zh-title">配件报价单</p>
      <p class="lead">Please write the unit price in US dollars per piece. 请在每一项填写单价，单位：美元 / 件。</p>
      <p class="meta">70 items · 70 项</p>
      <p class="save-row">
        <button type="button" id="save-file">Сохранить цены в файл · 保存到文件</button>
        <span class="save-state" id="save-state"></span>
      </p>
    </header>
    <form id="quote">
      <div class="grid">
{body}
      </div>
    </form>
    <p class="foot">UNIT PRICE USD / PC · 单价为美元 / 件。Prices on this sheet only. 本页只列报价。</p>
  </div>
  <script>
    (function () {{
      var form = document.getElementById("quote");
      var state = document.getElementById("save-state");
      var button = document.getElementById("save-file");
      form.addEventListener("submit", function (e) {{ e.preventDefault(); }});
      var key = "intergasservice-fittings-prices";
      var saved = {{}};
      try {{ saved = JSON.parse(localStorage.getItem(key) || "{{}}"); }} catch (e) {{}}
      var inputs = form.querySelectorAll("input[data-no]");

      function remember() {{
        try {{ localStorage.setItem(key, JSON.stringify(saved)); }} catch (err) {{}}
      }}

      for (var i = 0; i < inputs.length; i++) {{
        (function (input) {{
          var no = input.getAttribute("data-no");
          if (Object.prototype.hasOwnProperty.call(saved, no)) input.value = saved[no];
          input.addEventListener("input", function () {{
            saved[no] = input.value;
            remember();
            state.textContent = "Сохранено в этом браузере · 已保存在此浏览器";
          }});
        }})(inputs[i]);
      }}

      button.addEventListener("click", function () {{
        var root = document.documentElement.cloneNode(true);
        var live = document.querySelectorAll("input[data-no]");
        var copy = root.querySelectorAll("input[data-no]");
        for (var n = 0; n < live.length; n++) copy[n].setAttribute("value", live[n].value);
        var copyState = root.querySelector("#save-state");
        if (copyState) copyState.textContent = "";
        var html = "<!DOCTYPE html>\\n" + root.outerHTML;
        var blob = new Blob([html], {{ type: "text/html;charset=utf-8" }});
        var url = URL.createObjectURL(blob);
        var link = document.createElement("a");
        link.href = url;
        link.download = "index.html";
        document.body.appendChild(link);
        link.click();
        link.remove();
        setTimeout(function () {{ URL.revokeObjectURL(url); }}, 1000);
        state.textContent = "Файл index.html скачан. Замените им страницу в той же папке — цены будут внутри файла. 请用下载的文件替换原页面。";
      }});
    }})();
  </script>
</body>
</html>
"""


def main():
    z = zipfile.ZipFile(XLSX)
    data = cell_map(z, shared_strings(z))
    items = items_from_sheet(data, z)
    IMG_DIR.mkdir(exist_ok=True)
    for old in IMG_DIR.glob("*"):
        old.unlink()
    total = 0
    for item in items:
        raw = z.read("xl/media/" + item["media"])
        dest = IMG_DIR / f"no-{item['no']}.jpg"
        save_jpeg(raw, dest)
        total += dest.stat().st_size
    html_path = ROOT / "index.html"
    html_path.write_text(render(items), encoding="utf-8")
    print(f"items {len(items)}")
    print(f"images {total} bytes")
    print(f"html {html_path.stat().st_size} bytes")
    print("first", items[0]["label"], items[0]["name"][:60])
    print("last", items[-1]["label"], items[-1]["name"][:60])


if __name__ == "__main__":
    main()
