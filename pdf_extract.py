#!/usr/bin/env python3
"""
pdf_extract.py - estrae da un PDF testo, tabelle, immagini e grafici (grafici -> CSV).

Uso:
    python pdf_extract.py documento.pdf -o output --pages 1-5,8
    python pdf_extract.py documento.pdf --calib calib.json   # calibrazione assi (opzionale)

calib.json:
    grafici vettoriali (nome del CSV senza .csv): valori agli estremi della cornice degli assi
        {"p7_g2": {"y": [0, 100], "x": [0.001, 1], "xlog": true}}     # y: [basso, alto]; x: [sinistra, destra]
    grafici raster (nome immagine): due punti noti per asse, in pixel
        {"p3_i1.png": {"y": [[250, 0], [50, 10]], "x": [[40, 0], [300, 5]]}}

Dipendenze: pip install pymupdf pdfplumber numpy pillow

Output (cartella -o):
    testo.md                     testo pagina per pagina
    tabelle/pN_tK.csv            tabelle vere e proprie
    immagini/pN_iK.png           immagini incorporate
    grafici/pN_gK.csv            grafici vettoriali (barre / linee) -> tabella
    grafici/pN_iK_raster.csv     grafici raster digitalizzati (colori -> serie)
    riepilogo.json               cosa e' stato trovato e avvertenze
I CSV usano ';' come separatore e UTF-8 con BOM (si aprono bene in Excel italiano).
"""
import argparse, csv, io, json, re
from pathlib import Path

import warnings
warnings.filterwarnings("ignore", category=FutureWarning)
import fitz  # PyMuPDF
import numpy as np
import pdfplumber
from PIL import Image


# ---------------------------------------------------------------- utilita'
def to_num(s):
    s = s.strip().replace("\u2212", "-").replace("%", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def hexcol(c):
    return "#%02x%02x%02x" % tuple(int(round(v * 255)) for v in c)


def write_csv(path, header, rows):
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(header)
        w.writerows(rows)


def parse_pages(spec, n):
    if not spec:
        return list(range(n))
    out = set()
    for part in spec.split(","):
        a, _, b = part.partition("-")
        out.update(range(int(a) - 1, int(b or a)))
    return sorted(p for p in out if 0 <= p < n)


def linfit(px, val):
    """Retta valore = a*px + b; None se i punti non sono coerenti."""
    if len(px) < 2 or len(set(px)) < 2:
        return None
    a, b = np.polyfit(px, val, 1)
    res = np.abs(np.polyval([a, b], px) - val).max()
    if res > 0.02 * (max(val) - min(val) or 1):
        return None
    return a, b


# ------------------------------------------------- grafici vettoriali (PDF)
def y_calibration(words, frame, xmin, ymax, ytop):
    """Etichette numeriche dell'asse Y a sinistra dei dati (stessa colonna, allineate a destra)."""
    groups = {}
    for x0, y0, x1, y1, t, *_ in words:
        v = to_num(t)
        cy = (y0 + y1) / 2
        if v is None or x1 > xmin + 2 or x0 < frame.x0 - 90 or not (ytop - 6 <= cy <= ymax + 6):
            continue
        groups.setdefault(round(x1 / 4), []).append((cy, v))
    best = max(groups.values(), key=len) if groups else []
    if len(best) < 2:
        return None
    px, val = zip(*best)
    return linfit(np.array(px), np.array(val))


def x_labels(words, base, xmin, xmax):
    """Etichette sotto l'asse X. Numeriche -> una per parola; testuali -> parole vicine unite."""
    cand = [w for w in words if base - 1 <= w[1] <= base + 40 and xmin - 30 <= (w[0] + w[2]) / 2 <= xmax + 30]
    if not cand:
        return []
    row = min(w[1] for w in cand)
    cand = sorted((w for w in cand if w[1] <= row + 3), key=lambda w: w[0])
    if all(to_num(w[4]) is not None for w in cand):
        return [{"t": w[4], "cx": (w[0] + w[2]) / 2} for w in cand]
    labels = []
    for w in cand:
        if labels and w[0] - labels[-1]["x1"] < 5:
            labels[-1]["t"] += " " + w[4]
            labels[-1]["x1"] = w[2]
        else:
            labels.append({"t": w[4], "x0": w[0], "x1": w[2]})
    for l in labels:
        l["cx"] = (l["x0"] + l["x1"]) / 2
    return labels


def find_frames(draws):
    """Cornici degli assi: rettangoli solo-contorno abbastanza grandi (un grafico = una cornice)."""
    fr = []
    for d in draws:
        r = d["rect"]
        if not d.get("fill") and len(d["items"]) == 1 and d["items"][0][0] == "re" and r.width > 100 and r.height > 60:
            if not any(abs(r.x0 - f.x0) < 1 and abs(r.y0 - f.y0) < 1 and abs(r.x1 - f.x1) < 1 for f in fr):
                fr.append(r)
    return fr


def collect(ds, area):
    bars, lines, legend = {}, {}, []
    for d in ds:
        r, its, fill, stroke = d["rect"], d["items"], d.get("fill"), d.get("color")
        if fill and len(its) == 1 and its[0][0] in ("re", "qu"):
            if min(fill) > 0.97 or r.width < 1 or r.height < 1 or r.width * r.height > 0.8 * area:
                continue
            bars.setdefault(hexcol(fill), []).append(r)
        elif not fill and stroke and all(i[0] == "l" for i in its):
            pts = [its[0][1]] + [i[2] for i in its]
            if len(its) == 1 and abs(pts[0].y - pts[1].y) < 0.5 and r.width < 45:
                legend.append((hexcol(stroke), r))          # campione di legenda
            elif len(its) >= 2 and len({round(p.x, 1) for p in pts}) > 1 and len({round(p.y, 1) for p in pts}) > 1:
                lines.setdefault(hexcol(stroke), []).append(pts)
    return bars, lines, legend


def legend_names(legend, words):
    names = {}
    for col, r in legend:
        cy = (r.y0 + r.y1) / 2
        ws = sorted((w for w in words if abs((w[1] + w[3]) / 2 - cy) < 4 and r.x1 - 1 <= w[0] <= r.x1 + 45), key=lambda w: w[0])
        txt = []
        for w in ws:
            if txt and w[0] - txt[-1][2] > 10:
                break
            txt.append(w)
        if txt:
            names.setdefault(col, " ".join(w[4] for w in txt))
    return names


def vector_charts(page, outdir, pno, summary, keep_uncal=False, calibs=None):
    calibs = calibs or {}
    words = page.get_text("words")
    draws = page.get_drawings()
    frames = find_frames(draws)
    if frames:
        panels = [(fr, fr + (-1, -1, 1, 1)) for fr in frames]
    else:   # nessuna cornice: usa i cluster di disegni
        draws2 = [d for d in draws if not (d.get("fill") and min(d["fill"]) > 0.97)]
        try:
            panels = [(None, c) for c in page.cluster_drawings(drawings=draws2)]
        except Exception:
            panels = [(None, page.rect)]
    k = 0
    for fr, cr in panels:
        ds = [d for d in draws if cr.contains(d["rect"]) and d["rect"] != fr]
        bars, lines, legend = collect(ds, cr.width * cr.height)
        data_pts = sum(len(v) for v in bars.values()) + sum(len(p) for v in lines.values() for p in v)
        if data_pts < 3:
            continue
        xs = [r.x0 for v in bars.values() for r in v] + [p.x for v in lines.values() for s in v for p in s]
        xmax_d = max([r.x1 for v in bars.values() for r in v] + [p.x for v in lines.values() for s in v for p in s])
        frame = fr or cr
        base = frame.y1 if fr else max(d["rect"].y1 for d in ds)
        xmin = frame.x0 if fr else min(xs)
        cal = y_calibration(words, frame, xmin, base, frame.y0)
        name_id = f"p{pno + 1}_g{k + 1}"
        user = calibs.get(name_id, {})
        warn = []
        if "y" in user and fr is not None:             # [valore al bordo inferiore, valore al bordo superiore]
            (v0, v1) = user["y"]
            a = (v1 - v0) / (frame.y0 - frame.y1)
            b = v0 - a * frame.y1
            cal = (a, b)
        if cal is None:
            longest = max([len(q) for v in lines.values() for q in v] + [0])
            if (fr is None and not keep_uncal) or not (longest >= 6 or sum(map(len, bars.values())) >= 3):
                continue                     # senza cornice ne' asse Y numerico: quasi sempre uno schema
            warn.append("etichette asse Y non presenti nel testo: valori normalizzati 0-1 nella cornice (usa --calib)")
            hh = frame.height if fr else 1
            f = lambda y: (base - y) / hh
            zero_y = base
        else:
            a, b = cal
            if bars and "y" not in user:
                bases = [round(r.y1, 1) for v in bars.values() for r in v]
                common = max(set(bases), key=bases.count)
                vmax = max(abs(a * r.y0 + b) for v in bars.values() for r in v)
                if abs(a * common + b) < 0.03 * vmax:
                    b = -a * common
            f = lambda y: a * y + b
            zero_y = -b / a if a else base

        labels = x_labels(words, base, frame.x0 if fr else min(xs), frame.x1 if fr else xmax_d)
        xcal, xlog = None, False
        if len(labels) >= 2 and all(to_num(l["t"]) is not None for l in labels):
            cx = np.array([l["cx"] for l in labels]); vals = np.array([to_num(l["t"]) for l in labels])
            xcal = linfit(cx, vals)
            if xcal is None and (vals > 0).all():            # asse logaritmico
                xcal, xlog = linfit(cx, np.log10(vals)), True
        if "x" in user and fr is not None:                  # [valore a sinistra, valore a destra]
            xlog = bool(user.get("xlog", False))
            u0, u1 = user["x"]
            if xlog:
                u0, u1 = np.log10(u0), np.log10(u1)
            sa = (u1 - u0) / frame.width
            xcal = (sa, u0 - sa * frame.x0)
            labels = []
        no_x = not labels and not xcal and fr is not None
        if no_x:
            warn.append("etichette asse X non presenti nel testo: x normalizzata 0-1 nella cornice (usa --calib)")

        def cat(x):
            if xcal:
                v = xcal[0] * x + xcal[1]
                return float("%.3g" % 10 ** v) if xlog else round(v, 2)
            if labels:
                return min(labels, key=lambda l: abs(l["cx"] - x))["t"]
            if no_x:
                return round((x - frame.x0) / frame.width, 4)
            return round(x, 1)

        names = legend_names(legend, words)
        table, series = {}, []
        for col, rects in bars.items():
            series.append(col)
            for r in rects:
                v = f(r.y0) if abs(r.y1 - zero_y) < abs(r.y0 - zero_y) else f(r.y1)
                table.setdefault((cat((r.x0 + r.x1) / 2), (r.x0 + r.x1) / 2), {})[col] = round(float(v), 4)
        for col, polys in lines.items():
            series.append(col)
            for pts in polys:
                for p in pts:
                    table.setdefault((cat(p.x), p.x), {})[col] = round(float(f(p.y)), 4)
        merged = {}
        for (c, x), vals in sorted(table.items(), key=lambda kv: kv[0][1]):
            merged.setdefault(c, {}).update(vals)
        series = list(dict.fromkeys(series))
        title = ""
        near = sorted((w for w in words if frame.y1 < w[1] < frame.y1 + 70 and frame.x0 - 30 <= w[0] <= frame.x1 and w[4].startswith("Figure")),
                      key=lambda w: w[1])
        if near:
            y0 = near[0][1]
            title = " ".join(w[4] for w in sorted((w for w in words if abs(w[1] - y0) < 3 and frame.x0 - 30 <= w[0] <= frame.x1 + 30), key=lambda w: w[0]))
        k += 1
        hdr = [names.get(s, s) for s in series]
        hdr = [h if hdr.count(h) == 1 else f"{h} ({s})" for h, s in zip(hdr, series)]
        write_csv(outdir / "grafici" / f"p{pno + 1}_g{k}.csv",
                  [("x (log)" if xlog else "x/categoria")] + hdr,
                  [[c] + [v.get(s, "") for s in series] for c, v in merged.items()])
        summary["grafici_vettoriali"].append({"pagina": pno + 1, "file": f"p{pno + 1}_g{k}.csv", "titolo": title,
                                              "tipo": "barre" if bars else "linee", "asse_x_log": xlog, "avvisi": warn})


# ------------------------------------------------- grafici raster (immagini)
def chart_like(arr):
    white = (arr.min(axis=2) > 235).mean()
    sat = ((arr.max(2).astype(int) - arr.min(2)) > 60).mean()
    return white > 0.5 and 0.003 < sat < 0.4


def raster_digitize(arr, calib):
    """Segmenta per colore; ogni colore e' una serie. Barre se blocchi rettangolari, altrimenti linea."""
    sat = (arr.max(2).astype(int) - arr.min(2)) > 60
    q = (arr // 32).astype(int)
    packed = q[..., 0] * 64 + q[..., 1] * 8 + q[..., 2]
    vals, cnt = np.unique(packed[sat], return_counts=True)
    keep = [v for v, c in sorted(zip(vals, cnt), key=lambda t: -t[1])[:6] if c >= max(150, 0.02 * sat.sum())]
    ys_c, xs_c = np.where(sat)
    ytop, ybot = ys_c.min(), ys_c.max()

    ycal = linfit(np.array([p for p, _ in calib["y"]], float), np.array([v for _, v in calib["y"]], float)) if calib and "y" in calib else None
    xcal = linfit(np.array([p for p, _ in calib["x"]], float), np.array([v for _, v in calib["x"]], float)) if calib and "x" in calib else None
    fy = (lambda y: ycal[0] * y + ycal[1]) if ycal else (lambda y: (ybot - y) / max(ybot - ytop, 1))
    fx = (lambda x: xcal[0] * x + xcal[1]) if xcal else (lambda x: x)

    rows = []
    for v in keep:
        mask = (packed == v) & sat
        cols = np.where(mask.any(0))[0]
        runs = np.split(cols, np.where(np.diff(cols) > 1)[0] + 1)
        tops = [np.array([np.argmax(mask[:, c]) for c in r]) for r in runs]
        is_bar = len(runs) >= 2 and all(len(r) >= 4 for r in runs) and all(t.std() < 2 for t in tops)
        name = "#%02x%02x%02x" % tuple(int(x * 32 + 16) for x in (v // 64, (v // 8) % 8, v % 8))
        if is_bar:
            for r, t in zip(runs, tops):
                rows.append([name, round(float(fx(r.mean())), 4), round(float(fy(np.median(t))), 4)])
        else:
            for c in cols[:: max(1, len(cols) // 40)]:
                yy = np.where(mask[:, c])[0]
                rows.append([name, round(float(fx(c)), 4), round(float(fy(yy.mean())), 4)])
    warn = [] if ycal else ["senza calibrazione: y normalizzata 0-1, x in pixel (vedi --calib)"]
    return rows, ("y" if ycal else "y_norm_0_1"), ("x" if xcal else "x_pixel"), warn


# ------------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("pdf")
    ap.add_argument("-o", "--out", default="output")
    ap.add_argument("--pages", help="es. 1-3,5")
    ap.add_argument("--calib", help="JSON di calibrazione, vedi sotto")
    ap.add_argument("--raster", action="store_true", help="digitalizza anche le immagini che sembrano grafici")
    ap.add_argument("--keep-uncalibrated", action="store_true", help="tieni anche i grafici senza asse Y numerico")
    ap.add_argument("--min-size", type=int, default=60, help="scarta immagini piu' piccole (px)")
    a = ap.parse_args()

    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    calibs = json.load(open(a.calib)) if a.calib else {}
    summary = {"tabelle": [], "immagini": [], "grafici_vettoriali": [], "grafici_raster": []}

    doc = fitz.open(a.pdf)
    pages = parse_pages(a.pages, len(doc))
    md = []

    with pdfplumber.open(a.pdf) as plumb:
        for pno in pages:
            page = doc[pno]
            # testo
            md.append(f"\n\n## Pagina {pno + 1}\n\n{page.get_text('text', sort=True).strip()}")

            # tabelle
            for t, tab in enumerate(plumb.pages[pno].extract_tables(), 1):
                name = f"p{pno + 1}_t{t}.csv"
                rows = [[(c or "").replace("\n", " ").strip() for c in r] for r in tab]
                if len(rows) < 2 or len(rows[0]) < 2 or max(len(c) for r in rows for c in r) > 150:
                    continue                      # falsi positivi (griglie di grafici)
                write_csv(out / "tabelle" / name, rows[0], rows[1:])
                summary["tabelle"].append(name)

            # immagini (+ digitalizzazione se sembrano grafici)
            for i, img in enumerate(page.get_images(full=True), 1):
                info = doc.extract_image(img[0])
                im = Image.open(io.BytesIO(info["image"])).convert("RGB")
                if min(im.size) < a.min_size:
                    continue
                name = f"p{pno + 1}_i{i}.png"
                (out / "immagini").mkdir(exist_ok=True)
                im.save(out / "immagini" / name)
                summary["immagini"].append(name)
                arr = np.array(im)
                if a.raster and chart_like(arr):
                    rows, ylab, xlab, warn = raster_digitize(arr, calibs.get(name))
                    if rows:
                        cname = name.replace(".png", "_raster.csv")
                        write_csv(out / "grafici" / cname, ["serie", xlab, ylab], rows)
                        summary["grafici_raster"].append({"immagine": name, "file": cname, "avvisi": warn})

            # grafici vettoriali
            vector_charts(page, out, pno, summary, a.keep_uncalibrated, calibs)

    (out / "testo.md").write_text("\n".join(md), encoding="utf-8")
    (out / "riepilogo.json").write_text(json.dumps(summary, indent=2, ensure_ascii=False), encoding="utf-8")
    print(json.dumps({k: len(v) for k, v in summary.items()}, indent=2, ensure_ascii=False))
    print(f"Output in: {out.resolve()}")


if __name__ == "__main__":
    main()
