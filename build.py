"""Build start.html, the Start Here wizard, from FCI's balcony pricing workbook.

    python build.py "<path to FCI .xlsx>"

Reads the unit schedule, prices, order-form wording and pictures from the
workbook and writes them into template.html, producing one self-contained
start.html in this folder. Units listed in not-required.csv (unit, year rebuilt)
get a "no waterproofing work is required" message instead. GitHub Pages serves
that file, so commit and push after a rebuild. Re-run it whenever FCI sends a
new workbook; keep the workbook itself out of this repository.

It also writes owner-balcony-tile.html from owner-balcony-tile.template.html,
filling in the tiles and layouts (names, descriptions, pictures as
img/guide-*) so that page offers what the workbook offers.

The other pages (index.html, pool-upper-patio.html, tile-technical-info.html,
with site.css and the rest of img/) are written by hand and are not touched by
this script.
"""
import base64
import html
import io
import json
import os
import sys

import openpyxl
from openpyxl.utils import get_column_letter
from PIL import Image

HERE = os.path.dirname(os.path.abspath(__file__))


def fail(msg):
    sys.exit("build.py: " + msg)


def text(ws, addr):
    v = ws[addr].value
    if v is None or str(v).strip() == "":
        fail(f"expected text in '{ws.title}'!{addr} but it is empty - has the sheet layout changed?")
    return str(v).strip()


def images_by_anchor(ws):
    out = {}
    for im in getattr(ws, "_images", []):
        a = im.anchor._from
        out[get_column_letter(a.col + 1) + str(a.row + 1)] = im._data()
    return out


def flatten(data):
    im = Image.open(io.BytesIO(data)).convert("RGBA")
    bg = Image.new("RGBA", im.size, "white")
    bg.alpha_composite(im)
    return bg.convert("RGB")


def uri(buf, mime):
    return f"data:{mime};base64," + base64.b64encode(buf.getvalue()).decode("ascii")


def jpg(data, maxw, q=82):
    im = flatten(data)
    if im.width > maxw:
        im = im.resize((maxw, round(im.height * maxw / im.width)), Image.LANCZOS)
    buf = io.BytesIO()
    im.save(buf, "JPEG", quality=q, optimize=True)
    return uri(buf, "image/jpeg")


def png(data, maxw, colors=None, keep_alpha=False):
    im = Image.open(io.BytesIO(data)).convert("RGBA") if keep_alpha else flatten(data)
    if im.width > maxw:
        im = im.resize((maxw, round(im.height * maxw / im.width)), Image.LANCZOS)
    if colors and not keep_alpha:
        im = im.quantize(colors=colors, method=Image.MEDIANCUT, dither=Image.NONE)
    buf = io.BytesIO()
    im.save(buf, "PNG", optimize=True)
    return uri(buf, "image/png")


def save(data_uri, name):
    """Write a picture built by jpg()/png() as a file in img/."""
    with open(os.path.join(HERE, "img", name), "wb") as f:
        f.write(base64.b64decode(data_uri.split(",", 1)[1]))


def balcony_page(txt, img):
    """Write owner-balcony-tile.html: the tile and layout choices as the workbook has them."""
    def split(name):  # 'X (included)' -> ('X', 'Included'); anything else is an upgrade / no charge
        if name.lower().endswith("(included)"):
            return name[:name.rfind("(")].strip(), True
        return name, False

    tiles = []
    for i, t in enumerate(txt["tile"]):
        save(img["tile"][i], f"guide-tile-{i + 1}.jpg")
        save(img["render"][i], f"guide-render-{i + 1}.jpg")
        name, included = split(t["name"])
        badge = '<span class="badge inc">Base Price</span>' if included else '<span class="badge">Upgrade</span>'
        tiles.append(
            f'    <div class="card">\n'
            f'      <img src="img/guide-tile-{i + 1}.jpg" alt="{html.escape(name)}: tile close-up">\n'
            f'      <img src="img/guide-render-{i + 1}.jpg" alt="{html.escape(name)}: rendering on a balcony">\n'
            f'      <div class="body"><h3>{html.escape(name)}</h3>{badge}<p>{html.escape(t["desc"])}</p></div>\n'
            f'    </div>')
    layouts = []
    for i, t in enumerate(txt["layout"]):
        save(img["layout"][i], f"guide-layout-{i + 1}.png")
        name, included = split(t["name"])
        badge = '<span class="badge inc">Included</span>' if included else ""
        layouts.append(
            f'    <div class="card">\n'
            f'      <img src="img/guide-layout-{i + 1}.png" alt="{html.escape(name)} layout pattern">\n'
            f'      <div class="body"><h3>{html.escape(name)}</h3>{badge}<p>{html.escape(t["desc"])}</p></div>\n'
            f'    </div>')

    with open(os.path.join(HERE, "owner-balcony-tile.template.html"), encoding="utf-8") as f:
        page = f.read()
    fills = {"<!--TILE_INTRO-->": html.escape(txt["tileIntro"]), "<!--TILES-->": "\n".join(tiles),
             "<!--LAYOUTS-->": "\n".join(layouts), "<!--TILE_COUNT-->": str(len(tiles)),
             "<!--LAYOUT_COUNT-->": str(len(layouts))}
    for marker, value in fills.items():
        if marker not in page:
            fail(f"owner-balcony-tile.template.html must contain the marker {marker}")
        page = page.replace(marker, value)
    page = page.replace("<!DOCTYPE html>", "<!DOCTYPE html>\n<!-- Written by build.py from "
                        "owner-balcony-tile.template.html: edit the template, not this file. -->", 1)
    with open(os.path.join(HERE, "owner-balcony-tile.html"), "w", encoding="utf-8") as f:
        f.write(page)


def main():
    if len(sys.argv) != 2:
        fail('usage: python build.py "<path to FCI .xlsx>"')
    src = sys.argv[1]
    wb = openpyxl.load_workbook(src, data_only=True)
    for name in ("Unit Schedule", "Order Form", "Takeoff", "Rates", "Selection Guide", "Joint Layouts"):
        if name not in wb.sheetnames:
            fail(f"sheet '{name}' not found in the workbook")

    # ---- units and prices (Unit Schedule is what the order form looks up) ----
    us = wb["Unit Schedule"]
    hdr = [str(c.value or "").strip() for c in us[4]]
    want = ["Unit #", "Stack", "Type", "Phase", "Proposed season", "Net SF", "",
            "BASE", "+ Historic Limestone", "+ Sabbia Marmo", "+ Outlander",
            "+ Dilex joints", "+ Caulked joints", "+ Edge trim"]
    for i, w in enumerate(want):
        if not hdr[i].startswith(w):
            fail(f"Unit Schedule column {get_column_letter(i + 1)} is '{hdr[i]}', expected '{w}'")
    units = {}
    for row in us.iter_rows(min_row=5, values_only=True):
        if not isinstance(row[0], (int, float)):
            continue
        r2 = lambda v: round(float(v), 2)
        units[str(int(row[0]))] = {
            "stack": str(row[1]).zfill(2), "type": str(row[2]), "phase": int(row[3]),
            "season": int(row[4]), "sf": int(row[5]), "base": r2(row[7]),
            "tile": [0, r2(row[8]), r2(row[9]), r2(row[10])],
            "joints": [r2(row[11]), r2(row[12]), 0],
            "trim": [r2(row[13]), 0],
        }
    if not units:
        fail("no units found in Unit Schedule")

    # ---- expansion joint facts per balcony type ----
    tk = wb["Takeoff"]
    joint_info = {}
    for col in range(3, tk.max_column + 1):
        t = tk.cell(4, col).value
        if t is None:
            continue
        joint_info[str(t)] = {"spacing": tk.cell(38, col).value, "lf": tk.cell(41, col).value,
                              "count": tk.cell(45, col).value}
    for u in units.values():
        if u["type"] not in joint_info:
            fail(f"balcony type {u['type']} is missing from the Takeoff sheet")

    # ---- wording, straight from the order form ----
    of = wb["Order Form"]
    T = lambda a: text(of, a)
    opts = lambda rows: [{"name": T(f"B{r}"), "desc": T(f"C{r}")} for r in rows]
    rates = wb["Rates"]
    txt = {
        "fciName": T("B2"), "fciLine": T("B3"), "endorsed": T("B4"), "formTitle": T("B5"),
        "building": T("B6"),
        "baseTitle": T("B17"), "baseDesc": T("B18"), "baseLabel": T("B19"),
        "tileTitle": T("B21"), "tileIntro": T("B22"), "tile": opts(range(24, 28)),
        "layoutTitle": T("B30"), "layout": opts(range(32, 37)),
        "jointsTitle": T("B39"), "jointsIntro": T("B40"), "joints": opts(range(43, 46)),
        "jointsNote": T("B46"),
        "trimTitle": T("B49"), "trimIntro": T("B50"), "trim": opts(range(52, 54)),
        "accessTitle": T("B56"), "accessIntro": T("B57"), "access": opts(range(59, 62)),
        "discTitle": T("B78"), "discText": T("B79"), "discCheck": T("C80"),
        "warrantyTitle": T("B82"), "warranty": [T(f"B{r}") for r in range(83, 88)],
        "payTitle": T("B89"), "pay": [T(f"B{r}") for r in range(90, 93)],
        "scopeTitle": T("B94"), "scope": [T("B95"), T("B96")],
        "deadline": text(rates, "B32"),
    }

    # ---- pictures ----
    sg = images_by_anchor(wb["Selection Guide"])
    jl = images_by_anchor(wb["Joint Layouts"])
    ofi = images_by_anchor(of)

    def need(d, key, sheet):
        if key not in d:
            fail(f"picture anchored at {sheet}!{key} not found - has the sheet layout changed?")
        return d[key]

    S = lambda k: need(sg, k, "Selection Guide")
    J = lambda k: need(jl, k, "Joint Layouts")
    img = {
        "logoFci": png(need(ofi, "B1", "Order Form"), 320, keep_alpha=True),
        "logoLE": png(need(ofi, "D1", "Order Form"), 420, keep_alpha=True),
        "tile": [jpg(S(c + "9"), 480) for c in "BDFH"],
        "render": [jpg(S(c + "10"), 640) for c in "BDFH"],
        "layout": [png(S(k), 360, colors=16) for k in ("B17", "D17", "F17", "H17", "B20")],
        "joints": [png(S(k), 480, colors=64) for k in ("C26", "E26", "H26")],
        "dilexPhoto": jpg(S("B26"), 420),
        "trimPhoto": jpg(S("B32"), 360),
        "trimSection": png(S("D32"), 480, colors=64),
    }
    # one expansion-joint drawing per upper-floor stack (ground floor is field laid out)
    drawings = {"A": J("B36"), "B": J("B71"), "C10": J("B106"), "C08": J("B141"),
                "D05": J("B176"), "D03": J("B211"), "E": J("B246")}
    img["jointPlan"] = {k: png(v, 1200, colors=32) for k, v in drawings.items()}
    stack_plan = {"01": "A", "06": "A", "02": "B", "07": "B", "10": "C10", "08": "C08",
                  "05": "D05", "03": "D03", "04": "E", "09": "E"}

    # ---- balconies already rebuilt: no waterproofing work, so no order form ----
    not_required = {}
    nr_path = os.path.join(HERE, "not-required.csv")
    if os.path.exists(nr_path):
        with open(nr_path, encoding="utf-8-sig") as f:
            for n, line in enumerate(f, 1):
                parts = [p.strip() for p in line.split(",")]
                if n == 1 or not parts[0]:
                    continue  # header or blank line
                if len(parts) < 2 or not parts[0].isdigit() or not parts[1].isdigit():
                    fail(f"not-required.csv line {n}: expected 'unit,year', got '{line.strip()}'")
                if parts[0] not in units:
                    fail(f"not-required.csv line {n}: unit {parts[0]} is not in the Unit Schedule")
                not_required[parts[0]] = int(parts[1])

    data = {
        "notRequired": not_required,
        "source": os.path.basename(src),
        "draft": "draft" in os.path.basename(src).lower(),
        "openSeason": min(u["season"] for u in units.values()),
        "units": units, "jointInfo": joint_info, "stackPlan": stack_plan,
        "text": txt, "img": img,
    }

    with open(os.path.join(HERE, "template.html"), encoding="utf-8") as f:
        tpl = f.read()
    marker = "/*DATA*/null"
    if tpl.count(marker) != 1:
        fail("template.html must contain the marker /*DATA*/null exactly once")
    blob = json.dumps(data, ensure_ascii=False).replace("</", "<\\/")
    out = os.path.join(HERE, "start.html")  # the wizard; index.html is the site's home page
    with open(out, "w", encoding="utf-8") as f:
        f.write(tpl.replace(marker, blob))

    balcony_page(txt, img)

    open_units = sorted(int(k) for k, u in units.items() if u["season"] == data["openSeason"])
    print(f"wrote {out} ({os.path.getsize(out) // 1024} KB)")
    print(f"{len(units)} units; {len(open_units)} open for {data['openSeason']}; "
          f"deadline {txt['deadline']}; draft banner {'ON' if data['draft'] else 'off'}")


if __name__ == "__main__":
    main()
