#!/usr/bin/env python3
"""
PmMockServer — a network-side stand-in for the USPS intranet hosts that the
Parts Management System downloads from, so a "naked install" can be exercised
on another laptop on this LAN.

Serves (all from the real data already downloaded on this machine):
  MTSC parts handbook (phbk):
    GET  /apps/phbk/index.php?msbookno=N&volno=V           sections list
    POST /apps/phbk/content/build_Tree_sections.php        sections list (fallback)
    POST /apps/phbk/ajax/section_figures.php               figures for a section
    GET  /apps/phbk/content/printfigandtable.php?...       the figure HTML page
  eMARS stockroom:
    GET  /pemarsnp/nm_national_stock.stockroom_by_site?p_site_id=ID
    GET  /pemarsnp/nm_national_stock.stockroom_criteria    sites <select>
  MTSC parts search (book list for Parsed-Parts-Volumes.csv):
    GET  /apps/mtsc/index.php                              books <select>

Run:  python server.py [--root <PartsMgmt folder>] [--port 8765]
"""
import argparse
import csv
import datetime
import html
import io
import json
import os
import re
import sys
import urllib.parse
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

DEFAULT_ROOT = r"C:\Users\JR\Desktop\Messy ass Desktop\PartsMgmt"
HERE = os.path.dirname(os.path.abspath(__file__))
LOG_PATH = os.path.join(HERE, "mock-requests.log")

DATA = {}


def norm(s: str) -> str:
    return re.sub(r"[^a-z0-9]", "", (s or "").lower())


def read_csv(path):
    with open(path, "r", encoding="utf-8-sig", newline="") as fh:
        return list(csv.DictReader(fh))


def load_data(root: str):
    data = {
        "root": root,
        "books": {},            # (msbookno, volumeUpper) -> book dict
        "booksByKey": {},
        "sites": [],            # [(id, name)]
        "site_pages": {},       # site id -> (kind, path)
        "volumes": [],          # [(msbookno, volume, full name)]
    }

    cfg_path = os.path.join(root, "Config.json")
    cfg = {}
    if os.path.exists(cfg_path):
        with open(cfg_path, "r", encoding="utf-8-sig") as fh:
            cfg = json.load(fh)

    # ---- sites.csv ----
    sites_path = os.path.join(root, "Dropdown CSVs", "sites.csv")
    if not os.path.exists(sites_path):
        sites_path = os.path.join(root, "Dropdown CSVs", "Sites.csv")
    if os.path.exists(sites_path):
        for row in read_csv(sites_path):
            sid = (row.get("Site ID") or "").strip()
            name = (row.get("Full Name") or "").strip()
            if sid and name:
                data["sites"].append((sid, name))

    # ---- Parsed-Parts-Volumes.csv ----
    pv_path = os.path.join(root, "Dropdown CSVs", "Parsed-Parts-Volumes.csv")
    if os.path.exists(pv_path):
        for row in read_csv(pv_path):
            ms = (row.get("MS Book No") or "").strip()
            vol = (row.get("Volume") or "").strip()
            name = (row.get("Full Name") or "").strip()
            if ms and vol and name:
                data["volumes"].append((ms, vol, name))

    # ---- parts books from Config + Volumes-to-URL.csv ----
    for bname, bval in (cfg.get("Books") or {}).items():
        volcsv = (bval or {}).get("VolumesToUrlCsvPath") or ""
        if not volcsv or not os.path.exists(volcsv):
            continue
        bookdir = os.path.dirname(volcsv)
        section_map = {}
        for k, v in ((bval or {}).get("SectionMap") or {}).items():
            m = re.match(r"Section\s+(\d+)$", k.strip())
            if m:
                section_map[int(m.group(1))] = (v or "").strip()
        rows = read_csv(volcsv)
        if not rows:
            continue
        msbook = (rows[0].get("MS Book No") or "").strip()
        volume = (rows[0].get("Volume") or "").strip()
        figs_by_sec = {}
        figs = {}
        for row in rows:
            figno = (row.get("Figure No.") or "").strip()
            title = (row.get("Name") or "").strip()
            secno = (row.get("Section No.") or "").strip()
            if not figno:
                continue
            try:
                secint = int(secno)
            except Exception:
                secint = 0
            figs_by_sec.setdefault(secint, []).append((figno, title))
            fpath = os.path.join(bookdir, "HTML and CSV Files", f"Figure {figno}.html")
            figs[figno] = {"title": title, "secno": secint, "path": fpath}
            if msbook == "":
                msbook = (row.get("MS Book No") or "").strip()
            if volume == "":
                volume = (row.get("Volume") or "").strip()
        secnums = sorted(set(list(section_map.keys()) + list(figs_by_sec.keys())))
        sections = []
        for n in secnums:
            nm = section_map.get(n, "")
            sections.append((n, nm))
        book = {
            "name": bname,
            "dir": bookdir,
            "msbookno": msbook,
            "volume": volume,
            "sections": sections,
            "figs_by_sec": figs_by_sec,
            "figs": figs,
        }
        data["books"][(msbook.upper(), volume.upper())] = book
        data["booksByKey"][norm(bname)] = book

    # ---- stockroom pages: saved HTML (local site) or CSV to synthesize ----
    pr = os.path.join(root, "Parts Room")
    sd = os.path.join(pr, "Same Day Parts Room")
    html_by_norm = {}
    csv_by_norm = {}
    for folder, store in ((pr, html_by_norm), (sd, html_by_norm)):
        if os.path.isdir(folder):
            for fn in os.listdir(folder):
                if fn.lower().endswith(".html"):
                    store.setdefault(norm(os.path.splitext(fn)[0]), os.path.join(folder, fn))
    if os.path.isdir(sd):
        for fn in os.listdir(sd):
            if fn.lower().endswith(".csv"):
                csv_by_norm.setdefault(norm(os.path.splitext(fn)[0]), os.path.join(sd, fn))
    for sid, name in data["sites"]:
        key = norm(name)
        if key in html_by_norm:
            data["site_pages"][sid] = ("file", html_by_norm[key])
        elif key in csv_by_norm:
            data["site_pages"][sid] = ("csv", csv_by_norm[key])
    return data


def esc_text(s: str) -> str:
    # Keep & as-is (the CSV scrape preserves raw & and Parse-HTMLToCSV does not
    # decode entities); only neutralise angle brackets so they cannot be read
    # as tags.
    return (s or "").replace("<", "&lt;").replace(">", "&gt;")


def synth_stockroom_html(csv_path: str) -> str:
    rows = read_csv(csv_path)
    out = io.StringIO()
    out.write('<!DOCTYPE html><html><head><meta charset="utf-8"></head><body><table class="stockroom">\n')
    for r in rows:
        nsn = r.get("Part (NSN)", "") or ""
        desc = r.get("Description", "") or ""
        qty = (r.get("QTY", "") or "0").strip()
        usage = (r.get("13 Period Usage", "") or "0").strip()
        loc = r.get("Location", "") or ""
        oems = []
        for i in (1, 2, 3):
            v = (r.get(f"OEM {i}", "") or "").strip()
            if v:
                oems.append(f'<DIV><SPAN class="OEM_NOTE">OEM:{i}</SPAN> {esc_text(v)}</DIV>')
        oem_cell = "\n".join(oems)
        out.write(
            '<TR class="MAIN" onMouseOver="this.className=\'HILITE\'" onMouseOut="this.className=\'MAIN\'">'
            f"<TD>{esc_text(nsn)}</TD><TD> {esc_text(desc)}</TD>"
            f'<TD style="text-align:right;">{esc_text(qty)}</TD>'
            f'<TD style="text-align:right;">{esc_text(usage)}</TD>'
            f"<TD>\n{oem_cell}\n</TD>"
            f"<TD>{esc_text(loc)}</TD></TR>\n"
        )
    out.write("</table></body></html>")
    return out.getvalue()


def sections_html(book):
    parts = ['<html><body><div id="Ryan_fault"><ul id="phbk_tree" class="treeview">']
    for n, nm in book["sections"]:
        # MTSC renders "Section N <name>"; the app strips the leading
        # "Section N " when it derives the bare SectionMap name.
        label = f"Section {n} {nm}".strip() if nm else f"Section {n}"
        parts.append(
            f'<li sno="{n}" special_char="{n}"><div class="hitarea"></div>'
            f"<span>{html.escape(label)}</span></li>"
        )
    parts.append("</ul></div></body></html>")
    return "".join(parts)


def figures_html(book, secno):
    parts = ["<html><body><ul>"]
    for figno, title in book["figs_by_sec"].get(secno, []):
        label = f"{figno} {title}".strip()
        parts.append(f'<li figno="{html.escape(figno)}"><span class="go_fig">{html.escape(label)}</span></li>')
    parts.append("</ul></body></html>")
    return "".join(parts)


def sites_select_html(sites):
    parts = [
        "<html><body><h1>eMARS Stockroom Criteria (mock)</h1>",
        '<form><select id="p_site_id" name="p_site_id">',
        '<option value="">-- Select a site --</option>',
    ]
    for sid, name in sites:
        parts.append(f'<option value="{html.escape(sid)}">{html.escape(name)}</option>')
    parts.append("</select></form></body></html>")
    return "".join(parts)


def volumes_select_html(volumes):
    parts = [
        "<html><body><h1>MTSC Parts Search (mock)</h1>",
        '<form><select id="msbookSelect" name="msbookSelect">',
        '<option value="">-- Select a handbook --</option>',
    ]
    for ms, vol, name in volumes:
        parts.append(
            f'<option value="{html.escape(ms)}" volno="{html.escape(vol)}">{html.escape(name)}</option>'
        )
    parts.append("</select></form></body></html>")
    return "".join(parts)


def index_html(data):
    b = sorted(data["books"].values(), key=lambda x: (x["msbookno"], x["volume"]))
    rows = "".join(
        f"<tr><td>{html.escape(x['msbookno'])}</td><td>{html.escape(x['volume'])}</td>"
        f"<td>{html.escape(x['name'])}</td><td>{len(x['figs'])}</td></tr>"
        for x in b
    )
    sites = ", ".join(sorted(f"{sid} {name}" for sid, name in data["sites"] if sid in data["site_pages"]))
    return (
        "<html><body><h1>PmMockServer (parts-management mock)</h1>"
        "<p>Reachable routes:</p><ul>"
        "<li>GET /apps/phbk/index.php?msbookno=N&amp;volno=V</li>"
        "<li>POST /apps/phbk/content/build_Tree_sections.php</li>"
        "<li>POST /apps/phbk/ajax/section_figures.php</li>"
        "<li>GET /apps/phbk/content/printfigandtable.php?msbookno=N&amp;volno=V&amp;secno=S&amp;figno=F</li>"
        "<li>GET /pemarsnp/nm_national_stock.stockroom_criteria</li>"
        "<li>GET /pemarsnp/nm_national_stock.stockroom_by_site?p_site_id=ID</li>"
        "<li>GET /apps/mtsc/index.php</li>"
        "</ul>"
        f"<p>Books: {len(b)} · Sites with stockroom pages: {len(data['site_pages'])} · "
        f"Parts volumes: {len(data['volumes'])}</p>"
        f"<table border=1 cellpadding=3><tr><th>MS</th><th>Vol</th><th>Book</th><th>Figures</th></tr>{rows}</table>"
        f"<p>Stockroom sites: {html.escape(sites)}</p>"
        "</body></html>"
    )


def log(line: str):
    stamp = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    text = f"{stamp} {line}"
    print(text, flush=True)
    try:
        with open(LOG_PATH, "a", encoding="utf-8") as fh:
            fh.write(text + "\n")
    except Exception:
        pass


class Handler(BaseHTTPRequestHandler):
    server_version = "PmMockServer/1.0"

    def log_message(self, fmt, *args):
        pass  # we log ourselves

    def _send(self, code: int, body, ctype="text/html; charset=utf-8"):
        if isinstance(body, str):
            body = body.encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        try:
            self.wfile.write(body)
        except Exception:
            pass

    def _params(self, body):
        q = urllib.parse.urlparse(self.path)
        params = {k.lower(): v[0] for k, v in urllib.parse.parse_qs(q.query, keep_blank_values=True).items()}
        if body:
            for k, v in urllib.parse.parse_qs(body, keep_blank_values=True).items():
                params.setdefault(k.lower(), v[0])
        return urllib.parse.urlparse(self.path).path, params

    def _book(self, params):
        ms = (params.get("msbookno") or params.get("booknum") or "").strip()
        vol = (params.get("volno") or params.get("vol") or "").strip()
        return DATA["books"].get((ms.upper(), vol.upper()))

    def _read_body(self):
        try:
            length = int(self.headers.get("Content-Length") or 0)
        except Exception:
            length = 0
        if length <= 0:
            return ""
        try:
            return self.rfile.read(length).decode("utf-8", "replace")
        except Exception:
            return ""

    def do_GET(self):
        body = ""
        path, params = self._params(body)
        self._route("GET", path, params, body)

    def do_POST(self):
        body = self._read_body()
        path, params = self._params(body)
        self._route("POST", path, params, body)

    def _route(self, method, path, params, body):
        p = path.rstrip("/") or "/"
        pl = p.lower()
        status = 404
        try:
            if pl == "/":
                self._send(200, index_html(DATA)); status = 200
            elif pl == "/apps/phbk/index.php":
                b = self._book(params)
                if b:
                    self._send(200, sections_html(b)); status = 200
                else:
                    self._send(404, "<h1>404 unknown book/volume</h1>")
            elif pl == "/apps/phbk/content/build_tree_sections.php":
                b = self._book(params)
                if b:
                    self._send(200, sections_html(b)); status = 200
                else:
                    self._send(404, "<h1>404 unknown book/volume</h1>")
            elif pl == "/apps/phbk/ajax/section_figures.php":
                b = self._book(params)
                sec = (params.get("section") or "0").strip()
                try:
                    secno = int(re.sub(r"[^0-9]", "", sec) or "0")
                except Exception:
                    secno = 0
                if b and secno:
                    self._send(200, figures_html(b, secno)); status = 200
                elif b:
                    self._send(200, figures_html(b, 0)); status = 200
                else:
                    self._send(404, "<h1>404 unknown book/volume</h1>")
            elif pl == "/apps/phbk/content/printfigandtable.php":
                b = self._book(params)
                figno = (params.get("figno") or "").strip()
                fig = (b or {}).get("figs", {}).get(figno) if b else None
                if fig and os.path.exists(fig["path"]):
                    with open(fig["path"], "rb") as fh:
                        self._send(200, fh.read()); status = 200
                else:
                    self._send(404, f"<h1>404 figure {html.escape(figno)} not hosted</h1>")
            elif pl == "/pemarsnp/nm_national_stock.stockroom_criteria":
                self._send(200, sites_select_html(DATA["sites"])); status = 200
            elif pl == "/pemarsnp/nm_national_stock.stockroom_by_site":
                sid = (params.get("p_site_id") or "").strip()
                page = DATA["site_pages"].get(sid)
                if page:
                    kind, path = page
                    if kind == "file":
                        with open(path, "rb") as fh:
                            self._send(200, fh.read()); status = 200
                    else:
                        self._send(200, synth_stockroom_html(path)); status = 200
                else:
                    self._send(404, f"<h1>404 no stockroom page for site {html.escape(sid)}</h1>")
            elif pl == "/apps/mtsc/index.php":
                self._send(200, volumes_select_html(DATA["volumes"])); status = 200
            else:
                self._send(404, f"<h1>404 {html.escape(path)}</h1>")
        except Exception as ex:  # never crash the server on one bad request
            status = 500
            try:
                self._send(500, f"<h1>500 {html.escape(str(ex))}</h1>")
            except Exception:
                pass
        finally:
            q = urllib.parse.urlparse(self.path).query
            log(f"{method} {path}?{q} -> {status}")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--root", default=DEFAULT_ROOT, help="PartsMgmt data folder to serve")
    ap.add_argument("--port", type=int, default=8765)
    ap.add_argument("--bind", default="0.0.0.0")
    args = ap.parse_args()

    global DATA
    DATA = load_data(args.root)
    if not DATA["books"]:
        print(f"WARNING: no parts books found under {args.root} (Config.json / Volumes-to-URL.csv)", flush=True)
    print(f"PmMockServer: root={args.root}", flush=True)
    print(f"  books={len(DATA['books'])} sites={len(DATA['sites'])} stockroom_pages={len(DATA['site_pages'])} parts_volumes={len(DATA['volumes'])}", flush=True)
    srv = ThreadingHTTPServer((args.bind, args.port), Handler)
    print(f"  listening on http://{args.bind}:{args.port}/  (LAN: http://192.168.1.155:{args.port}/)", flush=True)
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        print("stopping", flush=True)


if __name__ == "__main__":
    main()
