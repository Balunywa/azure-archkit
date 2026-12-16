"""Editable architecture drawings on 13.333 x 7.5 inch slides."""

import math
import os
from pathlib import Path

from lxml import etree
from PIL import ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE_DASH_STYLE as DASH
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches as I, Pt

FONT, BOLD = "Segoe UI", "Segoe UI Semibold"
INK, MUTED, FAINT = "1B1A19", "5C5A58", "8A8886"
BLUE, RED, GREY = "0078D4", "C4314B", "7B91A4"
X0, X1, Y0, Y1 = 0.42, 12.91, 1.0, 6.74
STEP = 0.205
STYLE = {
    "stage": ("F3F4F6", BLUE, 0.9, DASH.DASH, 0.04, "Stage"),
    "zone": (None, BLUE, 1.1, DASH.ROUND_DOT, 0.06, "Platform, tenant or region"),
    "subscription": ("EFF6FC", BLUE, 0.9, None, 0.06, "Subscription"),
    "boundary": (None, GREY, 1.0, None, 0.08, "Network, resource group or app"),
    "guard": (None, RED, 1.25, DASH.DASH, 0.1, "Policy or security boundary"),
    "bar": ("F7F8F9", "323130", 0.75, None, 0.04, "Shared services"),
    "optional": (None, "8A9AA7", 0.85, DASH.DASH, 0.06, "Optional"),
}
LINE = {
    "data": (None, "Data or call"),
    "optional": (DASH.DASH, "Optional, control or diagnostic"),
    "identity": (DASH.ROUND_DOT, "Identity or permission"),
}


def text_width(words, size, bold=False):
    names = (("seguisb.ttf", "segoeuib.ttf", "arialbd.ttf", "DejaVuSans-Bold.ttf")
             if bold else ("segoeui.ttf", "arial.ttf", "DejaVuSans.ttf"))
    for name in names:
        for candidate in (name, str(Path(os.environ.get("WINDIR", "C:\\Windows")) / "Fonts" / name)):
            try:
                return ImageFont.truetype(candidate, 200).getlength(words) / 200 * size / 72 * 1.04
            except OSError:
                continue
    return len(words) * size * 0.55 / 72


def text(sl, x, y, w, paragraphs, align="l"):
    """Each paragraph contains (words, point size, hex color, font) runs."""
    h = sum(max(r[1] for r in p) for p in paragraphs) * 1.16 / 72
    tb = sl.shapes.add_textbox(I(x), I(y), I(w), I(h))
    tf = tb.text_frame
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.word_wrap = False
    for i, runs in enumerate(paragraphs):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}[align]
        p.line_spacing = Pt(round(max(r[1] for r in runs) * 1.16, 2))
        for words, size, color, font in runs:
            r = p.add_run()
            r.text, r.font.size, r.font.name = words, Pt(size), font
            r.font.color.rgb = RGBColor.from_string(color)
    return tb


def shape(sl, kind, x, y, w, h, radius, fill, line, weight, dash=None):
    s = sl.shapes.add_shape(kind, I(x), I(y), I(w), I(h))
    if kind == MSO_SHAPE.ROUNDED_RECTANGLE:
        s.adjustments[0] = min(0.5, radius / min(w, h))
    s.shadow.inherit = False
    if fill:
        s.fill.solid()
        s.fill.fore_color.rgb = RGBColor.from_string(fill)
    else:
        s.fill.background()
    s.line.color.rgb, s.line.width = RGBColor.from_string(line), Pt(weight)
    if dash:
        s.line.dash_style = dash
    return s


def arrow(sl, pts, dash=None, both=False, end=True, color="323130", weight=1.0):
    if len(pts) == 2:
        s = sl.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, *(I(v) for p in pts for v in p))
    else:
        f = sl.shapes.build_freeform(I(pts[0][0]), I(pts[0][1]), scale=1.0)
        f.add_line_segments([(I(x), I(y)) for x, y in pts[1:]], close=False)
        s = f.convert_to_shape()
        s.fill.background()
    s.shadow.inherit = False
    s.line.color.rgb, s.line.width = RGBColor.from_string(color), Pt(weight)
    if dash:
        s.line.dash_style = dash
    ln = s.line._get_or_add_ln()
    for on, tag in ((both, "a:headEnd"), (end, "a:tailEnd")):
        if on:
            etree.SubElement(ln, qn(tag), type="triangle", w="med", len="med")
    return s


def circle(sl, n, cx, cy, d=STEP):
    s = shape(sl, MSO_SHAPE.OVAL, cx - d / 2, cy - d / 2, d, d, 0, BLUE, "FFFFFF", 1.0)
    tf, p = s.text_frame, s.text_frame.paragraphs[0]
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor, tf.word_wrap, p.alignment = MSO_ANCHOR.MIDDLE, False, PP_ALIGN.CENTER
    r = p.add_run()
    r.text, r.font.size, r.font.name = str(n), Pt(8.5 if len(str(n)) < 2 else 7.5), BOLD
    r.font.color.rgb = RGBColor(255, 255, 255)
    s.name = f"Step {n}"
    return s


def hit(a, b, gap=0.005):
    return (a[0] < b[2] - gap and a[2] > b[0] + gap
            and a[1] < b[3] - gap and a[3] > b[1] + gap)


def _finite(*values):
    if not all(isinstance(v, (int, float)) and math.isfinite(v) for v in values):
        raise ValueError("Coordinates and sizes must be finite numbers")


class Deck:
    def __init__(self, footer, icons="icons"):
        self.footer, self.icons, self.sheets = footer, Path(icons), []
        self.prs = self._presentation()

    @staticmethod
    def _presentation():
        prs = Presentation()
        prs.slide_width, prs.slide_height = I(13.333), I(7.5)
        return prs

    def sheet(self, kicker, title, subtitle, notes, size=10.5):
        _finite(size)
        if size <= 1:
            raise ValueError("Font size must exceed 1 pt")
        sheet = Sheet(self, kicker, title, subtitle, notes, size)
        self.sheets.append(sheet)
        return sheet

    def save(self, path):
        """Render afresh, save, print diagnostics, and return layout problems.

        Missing icons and wire crossings are separate advisory diagnostics on
        each sheet. Filesystem errors and invalid references raise exceptions.
        """
        for sheet in self.sheets:
            sheet._validate_flows()
        self.prs = self._presentation()
        total = [f"slide {i}: {p}" for i, s in enumerate(self.sheets, 1) for p in s.draw(i)]
        self.prs.save(path)
        missing = sorted({m for s in self.sheets for m in s.missing})
        crossed = [f"look at: slide {i}: {c}" for i, s in enumerate(self.sheets, 1) for c in s.crossed]
        print(*(total or ["no layout problems"]), *crossed,
              *[f"icon missing (gray square used): {m}" for m in missing],
              f"saved {path}", sep="\n")
        return total


class Sheet:
    def __init__(self, deck, kicker, title, subtitle, notes, size):
        self.deck, self.fs, self.head = deck, size, (kicker, title, subtitle, notes)
        self.boxes, self.nodes, self.flows, self.steps = {}, {}, [], []
        self.bad, self.missing, self.crossed = [], [], []
        self.icon = min(0.42, size * 0.034)

    def _new_id(self, id):
        if not isinstance(id, str) or not id:
            raise ValueError("An element id must be a nonempty string")
        if id in self.boxes or id in self.nodes:
            raise ValueError(f"Duplicate element id: {id}")

    def box(self, id, style, x, y, w, h, title="", note="", icon=None):
        """A styled container; stage titles sit above their containers."""
        self._new_id(id)
        if style not in STYLE:
            raise ValueError(f"Unknown box style: {style}")
        _finite(x, y, w, h)
        if w <= 0 or h <= 0:
            raise ValueError("Box width and height must be positive")
        self.boxes[id] = dict(style=style, x=x, y=y, w=w, h=h, title=title, note=note, icon=icon)

    def node(self, id, icon, cx, cy, name, caption="", side=None, optional=False):
        """Center an icon; put labels below it or beside it with side='l'/'r'."""
        self._new_id(id)
        _finite(cx, cy)
        if side not in (None, "l", "r"):
            raise ValueError("Label side must be None, 'l', or 'r'")
        names = [name] if isinstance(name, str) else list(name)
        if not names or not all(isinstance(t, str) and t for t in names):
            raise ValueError("A node needs at least one nonempty name")
        s, fs = self.icon, self.fs
        w = max([text_width(t, fs) for t in names] + [text_width(caption, fs - 1)])
        h = (len(names) * fs + (fs - 1 if caption else 0)) * 1.16 / 72
        if side:
            b = [cx - s / 2 - (w + 0.05 if side == "l" else 0), cy - max(s, h) / 2,
                 cx + s / 2 + (w + 0.05 if side == "r" else 0), cy + max(s, h) / 2]
        else:
            b = [cx - max(w, s) / 2, cy - s / 2, cx + max(w, s) / 2, cy + s / 2 + 0.025 + h]
        if optional:
            b = [b[0] - 0.06, b[1] - 0.06, b[2] + 0.06, b[3] + 0.06]
        self.nodes[id] = dict(icon=icon, cx=cx, cy=cy, names=names, caption=caption,
                              side=side, optional=optional, w=w, h=h, b=b)

    def flow(self, src, dst, kind="data", both=False, label="", n=None,
             turn_x=None, turn_y=None, via=None, shift=0):
        """Route between ids with optional explicit turns or corner points.

        Shift offsets ports by at most 0.12 inches. A pair offsets each end
        separately. With explicit via points, move those points instead.
        """
        if kind not in LINE:
            raise ValueError(f"Unknown flow kind: {kind}")
        if sum(v is not None for v in (turn_x, turn_y, via)) > 1:
            raise ValueError("Choose only one of turn_x, turn_y, or via")
        shift = tuple(shift) if isinstance(shift, (tuple, list)) else (shift, shift)
        if len(shift) != 2:
            raise ValueError("Shift must be a number or a pair")
        _finite(*shift)
        if any(abs(v) > 0.12 for v in shift):
            raise ValueError("Shift must be within +/-0.12 inches")
        if via is not None:
            via = [tuple(p) for p in via]
            if not via or any(len(p) != 2 for p in via):
                raise ValueError("Via needs one or more (x, y) points")
            for p in via:
                _finite(*p)
            if shift != (0, 0):
                raise ValueError("Move via points instead of using shift")
        for value in (turn_x, turn_y):
            if value is not None:
                _finite(value)
        self.flows.append(dict(src=src, dst=dst, kind=kind, both=both, label=label,
                               n=n, turn_x=turn_x, turn_y=turn_y, via=via, shift=shift))

    def step(self, n, x, y):
        _finite(x, y)
        self.steps.append((n, x, y))

    def _validate_flows(self):
        for f in self.flows:
            for id in (f["src"], f["dst"]):
                if id not in self.nodes and id not in self.boxes:
                    raise ValueError(f"Unknown flow endpoint: {id}")
            if f["src"] == f["dst"]:
                raise ValueError("Self flows need separate elements")

    def bounds(self, id):
        if id in self.nodes:
            return self.nodes[id]["b"]
        b = self.boxes[id]
        return [b["x"], b["y"], b["x"] + b["w"], b["y"] + b["h"]]

    def center(self, id):
        if id in self.nodes:
            return self.nodes[id]["cx"], self.nodes[id]["cy"]
        a, b, c, d = self.bounds(id)
        return (a + c) / 2, (b + d) / 2

    def port(self, id, toward, run):
        (cx, cy), (a, b, c, d), (tx, ty) = self.center(id), self.bounds(id), toward
        if id in self.nodes:
            k, near = self.nodes[id], self.icon * 0.42
            px = tx if abs(tx - cx) <= near else cx
            py = ty if abs(ty - cy) <= near else cy
            if run == "h":
                r = k["optional"] or k["side"]
                left, right = (a, c) if r else (cx - self.icon / 2, cx + self.icon / 2)
                return (left - 0.02, py) if tx < cx else (right + 0.02, py)
            return (px, b - 0.02) if ty < cy else (px, d + 0.02)
        if run == "h":
            return (a if tx < cx else c), min(max(ty, b), d)
        return min(max(tx, a), c), (b if ty < cy else d)

    def route(self, f):
        (sx, sy), (dx, dy) = self.center(f["src"]), self.center(f["dst"])
        s, d, box, (m, e) = f["src"], f["dst"], self.boxes, f["shift"]
        if f["via"]:
            v, near = list(f["via"]), self.icon * 0.42
            first, last = (
                "h" if (self.bounds(i)[1] <= p[1] <= self.bounds(i)[3]
                        if i in box else abs(p[1] - c) <= near) else "v"
                for i, p, c in ((s, v[0], sy), (d, v[-1], dy)))
            return [self.port(s, v[0], first)] + v + [self.port(d, v[-1], last)]
        A, B = self.bounds(s), self.bounds(d)
        if f["turn_x"] is not None:
            t = f["turn_x"]
            p, q = self.port(s, (t, sy + m), "h"), self.port(d, (t, dy + e), "h")
            return [p, (t, p[1]), (t, q[1]), q]
        if f["turn_y"] is not None:
            t = f["turn_y"]
            p, q = self.port(s, (sx + m, t), "v"), self.port(d, (dx + e, t), "v")
            return [p, (p[0], t), (q[0], t), q]
        for axis, run in ((1, "h"), (0, "v")):
            sp, dp = (sx, sy)[axis], (dx, dy)[axis]
            lo, hi = max(A[axis], B[axis]), min(A[axis + 2], B[axis + 2])
            at = sp if s not in box else dp if d not in box else (lo + hi) / 2
            fits = all(
                bounds[axis] <= at <= bounds[axis + 2] if id in box else abs(c - at) < 0.03
                for id, bounds, c in ((s, A, sp), (d, B, dp)))
            if fits:
                to = (dx, at + m) if run == "h" else (at + m, dy)
                back = (sx, at + e) if run == "h" else (at + e, sy)
                p, q = self.port(s, to, run), self.port(d, back, run)
                if abs(p[axis] - q[axis]) < 0.000001:
                    return [p, q]
        t = (A[2] + B[0]) / 2 if dx > sx else (B[2] + A[0]) / 2
        p, q = self.port(s, (t, sy + m), "h"), self.port(d, (t, dy + e), "h")
        return [p, (t, p[1]), (t, q[1]), q]

    def spot(self, pts, w, h, own, offset=0.0):
        best = (1e9, pts[0][0], pts[0][1])
        for p, q in zip(pts, pts[1:]):
            flat = abs(p[1] - q[1]) < 0.01
            run = abs(q[0] - p[0]) if flat else abs(q[1] - p[1])
            for i in range(41):
                t = i / 40
                x, y = p[0] + (q[0] - p[0]) * t, p[1] + (q[1] - p[1]) * t
                for side in ((-1, 1) if offset else (0,)):
                    cx = x + (0 if flat else side * (w / 2 + offset))
                    cy = y + (side * (h / 2 + offset) if flat else 0)
                    half = (w if flat else h) / 2 + 0.03
                    ends = max(0, half - t * run) + max(0, half + 0.12 - (1 - t) * run)
                    r = (cx - w / 2, cy - h / 2, cx + w / 2, cy + h / 2)
                    cost = ends * 8 + abs(t - 0.5) * 0.3 + (0.1 if side == 1 else 0) - min(run, 3) * 0.05
                    cost += 5 * sum(hit(r, o) for o in self.solid)
                    cost += 1.5 * sum(hit(r, o) for o in self.edges)
                    cost += 4 * sum(hit(r, o) for i2, o in self.wires if i2 != own)
                    if cost < best[0]:
                        best = (cost, cx, cy)
        return best

    def draw(self, number):
        self._validate_flows()
        self.bad, self.missing, self.crossed = [], [], []
        sl = self.deck.prs.slides.add_slide(self.deck.prs.slide_layouts[5])
        kicker, title, subtitle, notes = self.head
        fs, ts, bad = self.fs, min(self.fs + 1.5, 11.5), self.bad
        text(sl, X0, 0.11, 12, [[(kicker.upper(), 9.5, BLUE, BOLD)]])
        t = sl.shapes.title
        t.left, t.top, t.width, t.height = I(X0), I(0.27), I(X1 - X0), I(0.4)
        tf = t.text_frame
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor, tf.word_wrap, tf.text = MSO_ANCHOR.TOP, False, title
        r = tf.paragraphs[0].runs[0]
        tf.paragraphs[0].alignment = PP_ALIGN.LEFT
        r.font.size, r.font.name, r.font.color.rgb = Pt(21), BOLD, RGBColor.from_string(INK)
        text(sl, X0, 0.67, X1 - X0, [[(subtitle, 11, MUTED, FONT)]])
        text(sl, X0, 7.07, 8, [[(self.deck.footer, 9, FAINT, FONT)]])
        text(sl, X1 - 1, 7.07, 1, [[(str(number), 9, FAINT, FONT)]], "r")
        sl.notes_slide.notes_text_frame.text = notes
        for words, size, bold in ((title, 21, True), (subtitle, 11, False)):
            if text_width(words, size, bold) > X1 - X0:
                bad.append(f"headline or subtitle too long: {words!r}")

        self.solid, self.edges, self.wires, titles = [], [], [], {}
        for id, b in self.boxes.items():
            fill, line, weight, dash, radius, _ = STYLE[b["style"]]
            x, y, w, h = b["x"], b["y"], b["w"], b["h"]
            shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h, radius, fill, line, weight, dash).name = b["title"] or id
            self.edges.extend(((x, y, x + w, y), (x, y + h, x + w, y + h),
                               (x, y, x, y + h), (x + w, y, x + w, y + h)))
            if not b["title"]:
                continue
            th, stage = ts * 1.16 / 72, b["style"] == "stage"
            tw = text_width(b["title"], ts, not stage)
            if stage:
                titles[id] = (x + w / 2 - tw / 2, y - th - 0.045,
                              x + w / 2 + tw / 2, y - 0.045)
            else:
                ty = y + h / 2 - th / 2 if b["style"] == "bar" else y + 0.06
                tx = x + (0.37 if b["icon"] else 0.12)
                titles[id] = (tx - (0.27 if b["icon"] else 0), ty,
                              tx + tw + (0.15 + text_width(b["note"], fs - 0.5) if b["note"] else 0),
                              ty + th)
            self.solid.append(titles[id])
        for id, b in self.boxes.items():
            if id not in titles:
                continue
            a, c, d, e = titles[id]
            if b["style"] == "stage":
                text(sl, a - 0.2, c, d - a + 0.4, [[(b["title"], ts, BLUE, FONT)]], "c")
                continue
            if b["icon"]:
                self.picture(sl, b["icon"], a + 0.1, (c + e) / 2, 0.21, b["title"])
            runs = [(b["title"], ts, RED if b["style"] == "guard" else INK, BOLD)]
            if b["note"]:
                runs.append(("   " + b["note"], fs - 0.5, MUTED, FONT))
            text(sl, a + (0.27 if b["icon"] else 0), c, d - a + 0.2, [runs])
        self.solid.extend(k["b"] for k in self.nodes.values())
        lines = [self.route(f) for f in self.flows]
        for i, pts in enumerate(lines):
            self.wires.extend((i, (min(p[0], q[0]), min(p[1], q[1]),
                                    max(p[0], q[0]), max(p[1], q[1])))
                              for p, q in zip(pts, pts[1:]))
        for f, pts in zip(self.flows, lines):
            arrow(sl, pts, LINE[f["kind"]][0], f["both"]).name = f"{f['src']} to {f['dst']}"
        for k in self.nodes.values():
            a, b, c, d = k["b"]
            if k["optional"]:
                fill, line, weight, dash, radius, _ = STYLE["optional"]
                shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, a, b, c - a, d - b,
                      radius, fill, line, weight, dash)
            self.picture(sl, k["icon"], k["cx"], k["cy"], self.icon, " ".join(k["names"]))
            paras = [[(t, fs, INK, FONT)] for t in k["names"]]
            if k["caption"]:
                paras.append([(k["caption"], fs - 1, MUTED, FONT)])
            w = k["w"] + 0.1
            if k["side"]:
                x = k["cx"] + self.icon / 2 + 0.05 if k["side"] == "r" else k["cx"] - self.icon / 2 - 0.05 - w
                text(sl, x, k["cy"] - k["h"] / 2, w, paras, "l" if k["side"] == "r" else "r")
            else:
                text(sl, k["cx"] - w / 2, k["cy"] + self.icon / 2 + 0.025, w, paras, "c")
        for n, x, y in self.steps:
            self.solid.append((x - STEP / 2, y - STEP / 2, x + STEP / 2, y + STEP / 2))
            circle(sl, n, x, y)
        for i, (f, pts) in enumerate(zip(self.flows, lines)):
            if f["n"] is not None:
                cost, x, y = self.spot(pts, STEP, STEP, i)
                self.solid.append((x - STEP / 2, y - STEP / 2, x + STEP / 2, y + STEP / 2))
                circle(sl, f["n"], x, y)
                if cost > 3.9:
                    bad.append(f"step {f['n']} has no clear spot on {f['src']} to {f['dst']}")
        for i, (f, pts) in enumerate(zip(self.flows, lines)):
            if f["label"]:
                w, h = text_width(f["label"], fs - 0.5), (fs - 0.5) * 1.16 / 72
                cost, x, y = self.spot(pts, w, h, i, 0.025)
                self.solid.append((x - w / 2, y - h / 2, x + w / 2, y + h / 2))
                text(sl, x - w / 2 - 0.1, y - h / 2, w + 0.2,
                     [[(f["label"], fs - 0.5, MUTED, FONT)]], "c")
                if cost > 3.9:
                    bad.append(f"label {f['label']!r} has no clear spot")
        self.legend(sl)
        self.check(titles, lines)
        return bad

    def picture(self, sl, name, cx, cy, size, alt):
        if not isinstance(name, str) or not name or Path(name).name != name or "/" in name or "\\" in name:
            raise ValueError("Icon names must be file names without a path")
        f = self.deck.icons / f"{name}.png"
        if f.is_file():
            p = sl.shapes.add_picture(str(f), I(cx - size / 2), I(cy - size / 2), I(size), I(size))
            p._element.nvPicPr.cNvPr.set("descr", alt)
            p.name = alt
        else:
            shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, cx - size / 2, cy - size / 2,
                  size, size, 0.04, "E1DFDD", FAINT, 0.75).name = f"ICON NEEDED: {name}"
            self.missing.append(str(f))

    def legend(self, sl, y=6.94, size=8):
        kinds = [(k, LINE[k][1]) for k in LINE if any(f["kind"] == k for f in self.flows)]
        if any(f["both"] for f in self.flows):
            kinds.insert(1, ("both", "Two-way"))
        if self.steps or any(f["n"] is not None for f in self.flows):
            kinds.append(("step", "Step, see notes"))
        used = {b["style"] for b in self.boxes.values()}
        used |= {"optional" for k in self.nodes.values() if k["optional"]}
        kinds += [("optional box" if k == "optional" else k, STYLE[k][5])
                  for k in STYLE if k in used and k != "bar"]
        arrow(sl, [(X0, y - 0.12), (X1, y - 0.12)], end=False, color="D3DBE1", weight=0.75)
        wide = [(0.42 if k in LINE or k == "both" else 0.28) + text_width(w, size) for k, w in kinds]
        gap = min(0.3, (X1 - X0 - sum(wide)) / max(1, len(kinds) - 1))
        if gap < 0:
            self.bad.append("legend is too wide: split this into two slides")
            gap = 0
        x = X0
        for (k, words), w in zip(kinds, wide):
            lead = 0.42 if k in LINE or k == "both" else 0.28
            if lead == 0.42:
                arrow(sl, [(x, y), (x + 0.34, y)], LINE.get(k, (None,))[0], k == "both")
            elif k == "step":
                circle(sl, 1, x + 0.1, y, 0.18)
            else:
                fill, line, weight, dash, _, _ = STYLE[k.split()[0]]
                shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x, y - 0.065, 0.2, 0.13,
                      0.03, fill, line, weight, dash)
            text(sl, x + lead, y - 0.075, w - lead + 0.05, [[(words, size, MUTED, FONT)]])
            x += w + gap

    def check(self, titles, lines):
        bad, nodes, boxes = self.bad, list(self.nodes), list(self.boxes)

        def inside(a, b):
            return (a[0] >= b[0] - 0.01 and a[1] >= b[1] - 0.01
                    and a[2] <= b[2] + 0.01 and a[3] <= b[3] + 0.01)

        area = (X0 - 0.02, Y0 - 0.02, X1 + 0.02, Y1 + 0.02)
        for id in nodes + boxes:
            if not inside(self.bounds(id), area):
                bad.append(f"{id} leaves the drawing area: {[round(v, 2) for v in self.bounds(id)]}")
        for n, x, y in self.steps:
            if not inside((x - STEP / 2, y - STEP / 2, x + STEP / 2, y + STEP / 2), area):
                bad.append(f"step {n} leaves the drawing area")
        for i, a in enumerate(nodes):
            for b in nodes[i + 1:]:
                if hit(self.bounds(a), self.bounds(b)):
                    bad.append(f"{a} overlaps {b}")
            for b in boxes:
                B = self.bounds(b)
                if hit(self.bounds(a), B) and not inside(self.bounds(a), (B[0] + 0.05, B[1] + 0.05, B[2] - 0.05, B[3] - 0.05)):
                    bad.append(f"{a} sticks out of {b} or touches its edge")
                if b in titles and hit(self.bounds(a), titles[b]):
                    bad.append(f"{a} covers the title of {b}")
        for i, a in enumerate(boxes):
            A = self.bounds(a)
            for b in boxes[i + 1:]:
                B = self.bounds(b)
                if hit(A, B) and not inside(A, B) and not inside(B, A):
                    bad.append(f"{a} and {b} cross")
            if a in titles and self.boxes[a]["style"] != "stage" and titles[a][2] > A[2]:
                bad.append(f"the title of {a} is wider than the box")
            if a in titles and not inside(titles[a], area):
                bad.append(f"the title of {a} leaves the drawing area")
            for b in boxes:
                if a != b and a in titles and hit(titles[a], self.bounds(b)) and not inside(titles[a], self.bounds(b)):
                    bad.append(f"the title of {a} runs into {b}")
        for i, (f, pts) in enumerate(zip(self.flows, lines)):
            name = f"{f['src']} to {f['dst']}"
            for p, q in zip(pts, pts[1:]):
                if abs(p[0] - q[0]) > 0.01 and abs(p[1] - q[1]) > 0.01:
                    bad.append(f"{name} has a slanted line: line up its corners with the cx or cy of both icons")
                r = (min(p[0], q[0]), min(p[1], q[1]), max(p[0], q[0]), max(p[1], q[1]))
                if not inside(r, area):
                    bad.append(f"{name} leaves the drawing area")
                for id in nodes:
                    if id not in (f["src"], f["dst"]) and hit(r, self.bounds(id)):
                        bad.append(f"{name} runs through {id}")
                for j, o in self.wires:
                    flat, other = r[1] == r[3], o[1] == o[3]
                    if j > i and flat != other and hit(r, o, 0.03):
                        self.crossed.append(f"{name} crosses {self.flows[j]['src']} to {self.flows[j]['dst']}")
                    if j > i and (
                        min(r[2], o[2]) - max(r[0], o[0]) > 0.05 and abs(r[1] - o[1]) < 0.04 and flat and other
                        or min(r[3], o[3]) - max(r[1], o[1]) > 0.05 and abs(r[0] - o[0]) < 0.04 and not flat and not other
                    ):
                        bad.append(f"{name} lies on top of {self.flows[j]['src']} to {self.flows[j]['dst']}")
                for id, t in titles.items():
                    if hit(r, t):
                        bad.append(f"{name} crosses the title of {id}")
            run = sum(abs(p[0] - q[0]) + abs(p[1] - q[1]) for p, q in zip(pts, pts[1:]))
            if run < (0.2 if f["n"] is None else 0.45):
                bad.append(f"{name} is too short" + ("" if f["n"] is None else " for its step number"))
        if self.fs < 8:
            bad.append("text below 8 pt: split this into two slides")
