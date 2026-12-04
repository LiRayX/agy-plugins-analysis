#!/usr/bin/env python3
"""
High-fidelity OOXML (.pptx) parser for Antigravity 2.0 PPTX Preview plugin.
Uses Python standard library only (zipfile + xml.etree.ElementTree).
Outputs structured JSON with 96-DPI pixel coordinates (16:9 = 1280x720) and extracts media files.
"""

import colorsys
import hashlib
import json
import math
import os
import posixpath
import re
import sys
import zipfile
import xml.etree.ElementTree as ET

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}

A = f"{{{NS['a']}}}"
R = f"{{{NS['r']}}}"
P = f"{{{NS['p']}}}"
C = f"{{{NS['c']}}}"
REL = f"{{{NS['rel']}}}"

EMU_PER_PX = 9525.0  # 914400 EMU/in / 96 px/in
PT_TO_PX = 96.0 / 72.0

PRESET_COLORS = {
    "black": "000000", "white": "FFFFFF", "red": "FF0000", "green": "008000",
    "blue": "0000FF", "yellow": "FFFF00", "cyan": "00FFFF", "magenta": "FF00FF",
    "gray": "808080", "grey": "808080", "darkGray": "A9A9A9", "lightGray": "D3D3D3",
    "orange": "FFA500", "purple": "800080", "navy": "000080", "teal": "008080",
    "maroon": "800000", "olive": "808000", "silver": "C0C0C0", "lime": "00FF00",
    "aqua": "00FFFF", "fuchsia": "FF00FF", "dkRed": "8B0000", "dkBlue": "00008B",
    "dkGreen": "006400", "ltGray": "D3D3D3", "medGray": "808080", "dkGray": "A9A9A9",
}

DEFAULT_CLR_MAP = {
    "bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2",
    "accent1": "accent1", "accent2": "accent2", "accent3": "accent3",
    "accent4": "accent4", "accent5": "accent5", "accent6": "accent6",
    "hlink": "hlink", "folHlink": "folHlink",
}

DEFAULT_THEME_COLORS = {
    "dk1": "000000", "lt1": "FFFFFF", "dk2": "44546A", "lt2": "E7E6E6",
    "accent1": "4472C4", "accent2": "ED7D31", "accent3": "A5A5A5",
    "accent4": "FFC000", "accent5": "5B9BD5", "accent6": "70AD47",
    "hlink": "0563C1", "folHlink": "954F72",
}


def emu(val, default=0.0):
    if val is None:
        return default
    try:
        return float(val) / EMU_PER_PX
    except (ValueError, TypeError):
        return default


def resolve_part_path(base_part, target):
    if not target:
        return None
    if target.startswith("/"):
        return target.lstrip("/")
    base_dir = posixpath.dirname(base_part)
    return posixpath.normpath(posixpath.join(base_dir, target))


def rels_path_for(part_path):
    d = posixpath.dirname(part_path)
    b = posixpath.basename(part_path)
    return posixpath.join(d, "_rels", b + ".rels") if d else posixpath.join("_rels", b + ".rels")


def hex_to_rgb(h):
    h = h.strip().lstrip("#")
    if len(h) != 6:
        return (0, 0, 0)
    return (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def rgb_to_css(r, g, b, alpha=1.0):
    r = max(0, min(255, int(round(r))))
    g = max(0, min(255, int(round(g))))
    b = max(0, min(255, int(round(b))))
    if alpha >= 0.999:
        return f"#{r:02X}{g:02X}{b:02X}"
    return f"rgba({r},{g},{b},{alpha:.3f})"


def apply_color_transforms(rgb, elem):
    r, g, b = rgb[0] / 255.0, rgb[1] / 255.0, rgb[2] / 255.0
    alpha = 1.0

    for child in elem:
        tag = child.tag
        val_str = child.attrib.get("val")
        if val_str is None:
            continue
        try:
            v = float(val_str) / 100000.0
        except ValueError:
            continue

        if tag == A + "alpha":
            alpha = max(0.0, min(1.0, v))
        elif tag == A + "tint":
            r = r * v + (1.0 - v)
            g = g * v + (1.0 - v)
            b = b * v + (1.0 - v)
        elif tag == A + "shade":
            r *= v
            g *= v
            b *= v
        elif tag in (A + "lumMod", A + "lumOff", A + "satMod", A + "satOff"):
            h, l, s = colorsys.rgb_to_hls(r, g, b)
            if tag == A + "lumMod":
                l = max(0.0, min(1.0, l * v))
            elif tag == A + "lumOff":
                l = max(0.0, min(1.0, l + v))
            elif tag == A + "satMod":
                s = max(0.0, min(1.0, s * v))
            elif tag == A + "satOff":
                s = max(0.0, min(1.0, s + v))
            r, g, b = colorsys.hls_to_rgb(h, l, s)

    return rgb_to_css(r * 255.0, g * 255.0, b * 255.0, alpha)


class PptxParser:
    def __init__(self, pptx_path, media_dir):
        self.pptx_path = pptx_path
        self.media_dir = media_dir
        os.makedirs(media_dir, exist_ok=True)
        self.zf = zipfile.ZipFile(pptx_path, "r")
        self.xml_cache = {}
        self.rels_cache = {}
        self.media_exported = {}  # zip_path -> filename in media_dir
        self.theme_colors = dict(DEFAULT_THEME_COLORS)
        self.theme_fonts = {"major": "Microsoft YaHei", "minor": "Microsoft YaHei"}
        self.clr_map = dict(DEFAULT_CLR_MAP)
        self.slide_w = 1280.0
        self.slide_h = 720.0
        self.master_tx_styles = {}  # title / body / other -> {lvl: style}

    def close(self):
        self.zf.close()

    def read_xml(self, part_path):
        if not part_path:
            return None
        if part_path in self.xml_cache:
            return self.xml_cache[part_path]
        try:
            data = self.zf.read(part_path)
            root = ET.fromstring(data)
            self.xml_cache[part_path] = root
            return root
        except (KeyError, ET.ParseError):
            self.xml_cache[part_path] = None
            return None

    def read_rels(self, part_path):
        if part_path in self.rels_cache:
            return self.rels_cache[part_path]
        rp = rels_path_for(part_path)
        root = self.read_xml(rp)
        rels = {}
        if root is not None:
            for rel in root.findall(REL + "Relationship"):
                rid = rel.attrib.get("Id")
                target = rel.attrib.get("Target", "")
                rtype = rel.attrib.get("Type", "")
                mode = rel.attrib.get("TargetMode", "")
                if rid:
                    resolved = target if mode == "External" else resolve_part_path(part_path, target)
                    rels[rid] = {"target": resolved, "type": rtype, "external": mode == "External"}
        self.rels_cache[part_path] = rels
        return rels

    def export_media(self, zip_part):
        if not zip_part:
            return None
        if zip_part in self.media_exported:
            return self.media_exported[zip_part]
        try:
            data = self.zf.read(zip_part)
        except KeyError:
            return None
        ext = os.path.splitext(zip_part)[1].lower() or ".bin"
        digest = hashlib.sha1(data).hexdigest()[:16]
        fname = f"media_{digest}{ext}"
        out_path = os.path.join(self.media_dir, fname)
        if not os.path.exists(out_path):
            with open(out_path, "wb") as f:
                f.write(data)
        self.media_exported[zip_part] = fname
        return fname

    def parse_theme(self, theme_path):
        root = self.read_xml(theme_path)
        if root is None:
            return
        clr_scheme = root.find(".//" + A + "clrScheme")
        if clr_scheme is not None:
            for child in clr_scheme:
                tag = child.tag.split("}")[-1]
                srgb = child.find(A + "srgbClr")
                sysc = child.find(A + "sysClr")
                if srgb is not None and "val" in srgb.attrib:
                    self.theme_colors[tag] = srgb.attrib["val"]
                elif sysc is not None:
                    self.theme_colors[tag] = sysc.attrib.get("lastClr") or sysc.attrib.get("val") or "000000"

        font_scheme = root.find(".//" + A + "fontScheme")
        if font_scheme is not None:
            for kind, key in (("majorFont", "major"), ("minorFont", "minor")):
                fe = font_scheme.find(A + kind)
                if fe is not None:
                    ea = fe.find(A + "ea")
                    lat = fe.find(A + "latin")
                    ea_tf = ea.attrib.get("typeface", "") if ea is not None else ""
                    lat_tf = lat.attrib.get("typeface", "") if lat is not None else ""
                    chosen = lat_tf or ea_tf
                    if chosen and not chosen.startswith("+"):
                        self.theme_fonts[key] = chosen

    def resolve_color(self, container, clr_map=None, ph_clr=None):
        if container is None:
            return None
        cmap = clr_map or self.clr_map

        srgb = container.find(A + "srgbClr")
        if srgb is not None and "val" in srgb.attrib:
            return apply_color_transforms(hex_to_rgb(srgb.attrib["val"]), srgb)

        scheme = container.find(A + "schemeClr")
        if scheme is not None and "val" in scheme.attrib:
            key = scheme.attrib["val"]
            if key == "phClr" and ph_clr:
                rgb = hex_to_rgb(ph_clr)
            else:
                mapped = cmap.get(key, key)
                hex_val = self.theme_colors.get(mapped, self.theme_colors.get(key, "000000"))
                rgb = hex_to_rgb(hex_val)
            return apply_color_transforms(rgb, scheme)

        prst = container.find(A + "prstClr")
        if prst is not None and "val" in prst.attrib:
            hex_val = PRESET_COLORS.get(prst.attrib["val"], "000000")
            return apply_color_transforms(hex_to_rgb(hex_val), prst)

        sysc = container.find(A + "sysClr")
        if sysc is not None:
            hex_val = sysc.attrib.get("lastClr") or "000000"
            return apply_color_transforms(hex_to_rgb(hex_val), sysc)

        return None

    def parse_fill(self, parent_elem, rels, clr_map=None):
        if parent_elem is None:
            return None
        if parent_elem.find(A + "noFill") is not None:
            return {"type": "none"}

        sf = parent_elem.find(A + "solidFill")
        if sf is not None:
            c = self.resolve_color(sf, clr_map)
            if c:
                return {"type": "solid", "color": c}

        gf = parent_elem.find(A + "gradFill")
        if gf is not None:
            stops = []
            gs_lst = gf.find(A + "gsLst")
            if gs_lst is not None:
                for gs in gs_lst.findall(A + "gs"):
                    pos = float(gs.attrib.get("pos", 0)) / 1000.0
                    c = self.resolve_color(gs, clr_map) or "#FFFFFF"
                    stops.append({"pos": round(pos, 2), "color": c})
            stops.sort(key=lambda s: s["pos"])
            lin = gf.find(A + "lin")
            angle = 90.0
            if lin is not None and "ang" in lin.attrib:
                # OOXML angle: 0 = left->right (CSS 90deg), 90 = top->bottom (CSS 180deg)
                ooxml_deg = float(lin.attrib["ang"]) / 60000.0
                angle = (ooxml_deg + 90.0) % 360.0
            path_el = gf.find(A + "path")
            gtype = "radial" if path_el is not None else "linear"
            if stops:
                return {"type": "gradient", "gradType": gtype, "angle": round(angle, 1), "stops": stops}

        bf = parent_elem.find(A + "blipFill")
        if bf is not None:
            blip = bf.find(A + "blip")
            if blip is not None:
                rid = blip.attrib.get(R + "embed")
                if rid and rid in rels:
                    fname = self.export_media(rels[rid]["target"])
                    if fname:
                        return {"type": "image", "media": fname}

        return None

    def parse_line(self, sp_pr, style_el, rels, clr_map=None):
        ln = sp_pr.find(A + "ln") if sp_pr is not None else None
        if ln is not None:
            if ln.find(A + "noFill") is not None:
                return None
            fill = self.parse_fill(ln, rels, clr_map)
            width = emu(ln.attrib.get("w"), 1.0)
            dash_el = ln.find(A + "prstDash")
            dash = dash_el.attrib.get("val", "solid") if dash_el is not None else "solid"
            head_el = ln.find(A + "headEnd")
            tail_el = ln.find(A + "tailEnd")
            head = head_el.attrib.get("type", "none") if head_el is not None else "none"
            tail = tail_el.attrib.get("type", "none") if tail_el is not None else "none"
            color = None
            if fill and fill["type"] == "solid":
                color = fill["color"]
            elif fill and fill["type"] == "gradient" and fill["stops"]:
                color = fill["stops"][0]["color"]
            elif style_el is not None:
                ln_ref = style_el.find(A + "lnRef")
                if ln_ref is not None and ln_ref.attrib.get("idx", "0") != "0":
                    color = self.resolve_color(ln_ref, clr_map)
            if color:
                return {
                    "color": color,
                    "width": round(max(0.5, width), 2),
                    "dash": dash,
                    "headEnd": head,
                    "tailEnd": tail,
                }
        elif style_el is not None:
            ln_ref = style_el.find(A + "lnRef")
            if ln_ref is not None and ln_ref.attrib.get("idx", "0") != "0":
                color = self.resolve_color(ln_ref, clr_map)
                if color:
                    return {"color": color, "width": 1.0, "dash": "solid", "headEnd": "none", "tailEnd": "none"}
        return None

    def parse_shadow(self, sp_pr, clr_map=None):
        if sp_pr is None:
            return None
        eff = sp_pr.find(A + "effectLst")
        if eff is None:
            return None
        shdw = eff.find(A + "outerShdw")
        if shdw is None:
            return None
        blur = emu(shdw.attrib.get("blurRad"), 4.0)
        dist = emu(shdw.attrib.get("dist"), 3.0)
        dir_deg = float(shdw.attrib.get("dir", 2700000)) / 60000.0
        rad = math.radians(dir_deg)
        dx = dist * math.cos(rad)
        dy = dist * math.sin(rad)
        color = self.resolve_color(shdw, clr_map) or "rgba(0,0,0,0.22)"
        return {"dx": round(dx, 2), "dy": round(dy, 2), "blur": round(blur, 2), "color": color}

    def parse_font_name(self, rpr):
        if rpr is None:
            return None
        ea = rpr.find(A + "ea")
        lat = rpr.find(A + "latin")
        names = []
        for el in (lat, ea):
            if el is not None:
                tf = el.attrib.get("typeface", "")
                if tf:
                    if tf.startswith("+mj"):
                        tf = self.theme_fonts["major"]
                    elif tf.startswith("+mn"):
                        tf = self.theme_fonts["minor"]
                    if tf not in names:
                        names.append(tf)
        return ", ".join(names) if names else None

    def parse_run_props(self, rpr, default_props, clr_map=None):
        props = dict(default_props)
        if rpr is None:
            return props
        if "sz" in rpr.attrib:
            try:
                props["sz"] = round(float(rpr.attrib["sz"]) / 100.0 * PT_TO_PX, 2)
            except ValueError:
                pass
        if "b" in rpr.attrib:
            props["b"] = rpr.attrib["b"] in ("1", "true", "True")
        if "i" in rpr.attrib:
            props["i"] = rpr.attrib["i"] in ("1", "true", "True")
        if "u" in rpr.attrib:
            props["u"] = rpr.attrib["u"] not in ("none", "0", "false")
        if "strike" in rpr.attrib:
            props["strike"] = rpr.attrib["strike"] not in ("noStrike", "none", "0", "false")
        if "baseline" in rpr.attrib:
            try:
                props["baseline"] = int(rpr.attrib["baseline"])
            except ValueError:
                pass
        sf = rpr.find(A + "solidFill")
        if sf is not None:
            c = self.resolve_color(sf, clr_map)
            if c:
                props["color"] = c
        fn = self.parse_font_name(rpr)
        if fn:
            props["font"] = fn
        return props

    def parse_list_style_levels(self, lst_style, clr_map=None):
        levels = {}
        if lst_style is None:
            return levels
        for lvl in range(1, 10):
            ppr = lst_style.find(A + f"lvl{lvl}pPr")
            if ppr is not None:
                def_rpr = ppr.find(A + "defRPr")
                info = self.parse_run_props(def_rpr, {}, clr_map)
                if "algn" in ppr.attrib:
                    info["algn"] = ppr.attrib["algn"]
                if "marL" in ppr.attrib:
                    info["marL"] = emu(ppr.attrib["marL"])
                if "indent" in ppr.attrib:
                    info["indent"] = emu(ppr.attrib["indent"])
                bu_char = ppr.find(A + "buChar")
                bu_none = ppr.find(A + "buNone")
                if bu_none is not None:
                    info["bullet"] = None
                elif bu_char is not None:
                    info["bullet"] = bu_char.attrib.get("char", "•")
                levels[lvl - 1] = info
        return levels

    def parse_tx_body(self, tx_body, rels, clr_map=None, style_el=None, ph_type=None, ph_levels=None):
        if tx_body is None:
            return None
        body_pr = tx_body.find(A + "bodyPr")
        l_ins = emu(body_pr.attrib.get("lIns"), 9.6) if body_pr is not None else 9.6
        r_ins = emu(body_pr.attrib.get("rIns"), 9.6) if body_pr is not None else 9.6
        t_ins = emu(body_pr.attrib.get("tIns"), 4.8) if body_pr is not None else 4.8
        b_ins = emu(body_pr.attrib.get("bIns"), 4.8) if body_pr is not None else 4.8
        anchor = body_pr.attrib.get("anchor", "t") if body_pr is not None else "t"
        wrap = body_pr.attrib.get("wrap", "square") if body_pr is not None else "square"
        vert = body_pr.attrib.get("vert", "horz") if body_pr is not None else "horz"

        base_color = "#1A1A1C"
        if style_el is not None:
            fref = style_el.find(A + "fontRef")
            if fref is not None:
                fc = self.resolve_color(fref, clr_map)
                if fc:
                    base_color = fc

        local_levels = self.parse_list_style_levels(tx_body.find(A + "lstStyle"), clr_map)
        master_kind = "title" if ph_type in ("title", "ctrTitle") else ("body" if ph_type in ("body", "subTitle", "obj") else "other")
        master_levels = self.master_tx_styles.get(master_kind, {})

        paragraphs = []
        plain_lines = []
        auto_num_counters = {}

        for p_el in tx_body.findall(A + "p"):
            ppr = p_el.find(A + "pPr")
            lvl = int(ppr.attrib.get("lvl", 0)) if ppr is not None and "lvl" in ppr.attrib else 0

            # Merge inherited defaults: base -> master -> ph_layout -> local lstStyle -> pPr defRPr
            inherited = {"sz": round(18.0 * PT_TO_PX, 2), "b": False, "i": False, "u": False, "strike": False, "color": base_color, "font": self.theme_fonts["minor"]}
            for src in (master_levels.get(lvl), (ph_levels or {}).get(lvl), local_levels.get(lvl)):
                if src:
                    inherited.update({k: v for k, v in src.items() if v is not None})

            algn = inherited.get("algn", "l")
            mar_l = inherited.get("marL", 0.0)
            indent = inherited.get("indent", 0.0)
            spc_bef = 0.0
            spc_aft = 0.0
            ln_spc = None
            bullet = inherited.get("bullet")
            bullet_color = None

            if ppr is not None:
                if "algn" in ppr.attrib:
                    algn = ppr.attrib["algn"]
                if "marL" in ppr.attrib:
                    mar_l = emu(ppr.attrib["marL"])
                if "indent" in ppr.attrib:
                    indent = emu(ppr.attrib["indent"])
                def_rpr = ppr.find(A + "defRPr")
                if def_rpr is not None:
                    inherited = self.parse_run_props(def_rpr, inherited, clr_map)

                sb = ppr.find(A + "spcBef")
                if sb is not None:
                    sp = sb.find(A + "spcPts")
                    if sp is not None and "val" in sp.attrib:
                        spc_bef = float(sp.attrib["val"]) / 100.0 * PT_TO_PX
                sa = ppr.find(A + "spcAft")
                if sa is not None:
                    sp = sa.find(A + "spcPts")
                    if sp is not None and "val" in sp.attrib:
                        spc_aft = float(sp.attrib["val"]) / 100.0 * PT_TO_PX
                ls = ppr.find(A + "lnSpc")
                if ls is not None:
                    sp_pct = ls.find(A + "spcPct")
                    sp_pts = ls.find(A + "spcPts")
                    if sp_pct is not None and "val" in sp_pct.attrib:
                        ln_spc = {"type": "pct", "val": round(float(sp_pct.attrib["val"]) / 100000.0, 3)}
                    elif sp_pts is not None and "val" in sp_pts.attrib:
                        ln_spc = {"type": "px", "val": round(float(sp_pts.attrib["val"]) / 100.0 * PT_TO_PX, 2)}

                if ppr.find(A + "buNone") is not None:
                    bullet = None
                else:
                    bc = ppr.find(A + "buChar")
                    ba = ppr.find(A + "buAutoNum")
                    if bc is not None:
                        bullet = bc.attrib.get("char", "•")
                    elif ba is not None:
                        auto_num_counters[lvl] = auto_num_counters.get(lvl, int(ba.attrib.get("startAt", 1)) - 1) + 1
                        bullet = f"{auto_num_counters[lvl]}."
                    bclr = ppr.find(A + "buClr")
                    if bclr is not None:
                        bullet_color = self.resolve_color(bclr, clr_map)

            runs = []
            line_text_parts = []
            for child in p_el:
                if child.tag == A + "r":
                    t_el = child.find(A + "t")
                    txt = t_el.text if (t_el is not None and t_el.text is not None) else ""
                    rpr = child.find(A + "rPr")
                    rp = self.parse_run_props(rpr, inherited, clr_map)
                    href = None
                    if rpr is not None:
                        hl = rpr.find(A + "hlinkClick")
                        if hl is not None:
                            rid = hl.attrib.get(R + "id")
                            if rid and rid in rels and rels[rid]["external"]:
                                href = rels[rid]["target"]
                    run_obj = {
                        "text": txt,
                        "sz": rp["sz"],
                        "b": rp["b"],
                        "i": rp["i"],
                        "u": rp["u"],
                        "strike": rp["strike"],
                        "color": rp["color"],
                        "font": rp["font"],
                    }
                    if rp.get("baseline"):
                        run_obj["baseline"] = rp["baseline"]
                    if href:
                        run_obj["href"] = href
                    runs.append(run_obj)
                    line_text_parts.append(txt)
                elif child.tag == A + "br":
                    runs.append({"br": True, "sz": inherited["sz"]})
                    line_text_parts.append("\n")
                elif child.tag == A + "fld":
                    t_el = child.find(A + "t")
                    txt = t_el.text if (t_el is not None and t_el.text is not None) else ""
                    rpr = child.find(A + "rPr")
                    rp = self.parse_run_props(rpr, inherited, clr_map)
                    runs.append({
                        "text": txt, "sz": rp["sz"], "b": rp["b"], "i": rp["i"],
                        "u": rp["u"], "strike": rp["strike"], "color": rp["color"], "font": rp["font"],
                    })
                    line_text_parts.append(txt)

            end_rpr = p_el.find(A + "endParaRPr")
            end_sz = inherited["sz"]
            if end_rpr is not None and "sz" in end_rpr.attrib:
                try:
                    end_sz = round(float(end_rpr.attrib["sz"]) / 100.0 * PT_TO_PX, 2)
                except ValueError:
                    pass

            line_str = "".join(line_text_parts)
            if line_str.strip():
                plain_lines.append(line_str.strip())

            p_obj = {
                "algn": algn,
                "lvl": lvl,
                "marL": round(mar_l, 2),
                "indent": round(indent, 2),
                "spcBef": round(spc_bef, 2),
                "spcAft": round(spc_aft, 2),
                "endSz": end_sz,
                "runs": runs,
            }
            if ln_spc:
                p_obj["lnSpc"] = ln_spc
            if bullet and line_str.strip():
                p_obj["bullet"] = bullet
                if bullet_color:
                    p_obj["bulletColor"] = bullet_color
            paragraphs.append(p_obj)

        return {
            "lIns": round(l_ins, 2),
            "rIns": round(r_ins, 2),
            "tIns": round(t_ins, 2),
            "bIns": round(b_ins, 2),
            "anchor": anchor,
            "wrap": wrap,
            "vert": vert,
            "paragraphs": paragraphs,
            "plainText": "\n".join(plain_lines),
        }

    def parse_xfrm(self, xfrm):
        if xfrm is None:
            return None
        off = xfrm.find(A + "off")
        ext = xfrm.find(A + "ext")
        if off is None or ext is None:
            return None
        x = emu(off.attrib.get("x"))
        y = emu(off.attrib.get("y"))
        w = emu(ext.attrib.get("cx"))
        h = emu(ext.attrib.get("cy"))
        rot = float(xfrm.attrib.get("rot", 0)) / 60000.0
        flip_h = xfrm.attrib.get("flipH") in ("1", "true")
        flip_v = xfrm.attrib.get("flipV") in ("1", "true")
        return {"x": x, "y": y, "w": w, "h": h, "rot": rot, "flipH": flip_h, "flipV": flip_v}

    def parse_cust_geom(self, sp_pr, w, h):
        cg = sp_pr.find(A + "custGeom") if sp_pr is not None else None
        if cg is None:
            return None
        pl = cg.find(A + "pathLst")
        if pl is None:
            return None
        paths = []
        for path_el in pl.findall(A + "path"):
            pw = float(path_el.attrib.get("w", 0))
            ph = float(path_el.attrib.get("h", 0))
            sx = (w / pw) if pw > 0 else (1.0 / EMU_PER_PX)
            sy = (h / ph) if ph > 0 else (1.0 / EMU_PER_PX)
            cmds = []
            for cmd in path_el:
                t = cmd.tag.split("}")[-1]
                pts = cmd.findall(A + "pt")
                if t == "moveTo" and pts:
                    cmds.append(f"M {float(pts[0].attrib.get('x',0))*sx:.2f} {float(pts[0].attrib.get('y',0))*sy:.2f}")
                elif t == "lnTo" and pts:
                    cmds.append(f"L {float(pts[0].attrib.get('x',0))*sx:.2f} {float(pts[0].attrib.get('y',0))*sy:.2f}")
                elif t == "cubicBezTo" and len(pts) >= 3:
                    c_str = " ".join(f"{float(pt.attrib.get('x',0))*sx:.2f} {float(pt.attrib.get('y',0))*sy:.2f}" for pt in pts[:3])
                    cmds.append(f"C {c_str}")
                elif t == "quadBezTo" and len(pts) >= 2:
                    c_str = " ".join(f"{float(pt.attrib.get('x',0))*sx:.2f} {float(pt.attrib.get('y',0))*sy:.2f}" for pt in pts[:2])
                    cmds.append(f"Q {c_str}")
                elif t == "close":
                    cmds.append("Z")
            if cmds:
                paths.append(" ".join(cmds))
        return " ".join(paths) if paths else None

    def parse_chart(self, chart_part, clr_map=None):
        root = self.read_xml(chart_part)
        if root is None:
            return None
        title_parts = [t.text for t in root.findall(".//" + C + "title//" + A + "t") if t.text]
        title = "".join(title_parts).strip()

        plot = root.find(".//" + C + "plotArea")
        if plot is None:
            return None

        chart_types = [
            "barChart", "bar3DChart", "lineChart", "line3DChart",
            "pieChart", "pie3DChart", "doughnutChart", "areaChart",
            "scatterChart", "radarChart",
        ]
        chart_el = None
        chart_kind = "bar"
        for ct in chart_types:
            el = plot.find(C + ct)
            if el is not None:
                chart_el = el
                if "pie" in ct:
                    chart_kind = "pie"
                elif "doughnut" in ct:
                    chart_kind = "doughnut"
                elif "line" in ct:
                    chart_kind = "line"
                elif "area" in ct:
                    chart_kind = "area"
                elif "scatter" in ct:
                    chart_kind = "scatter"
                else:
                    bar_dir = el.find(C + "barDir")
                    chart_kind = "hbar" if (bar_dir is not None and bar_dir.attrib.get("val") == "bar") else "bar"
                break

        if chart_el is None:
            return None

        categories = []
        series_list = []
        default_palette = [
            "#" + self.theme_colors.get(f"accent{i}", "4472C4") for i in range(1, 7)
        ]

        for idx, ser in enumerate(chart_el.findall(C + "ser")):
            # Series name
            name = f"Series {idx + 1}"
            tx_v = ser.find(".//" + C + "tx//" + C + "v")
            if tx_v is not None and tx_v.text:
                name = tx_v.text.strip()

            # Categories (take from first series)
            if not categories:
                cat_pts = ser.findall(".//" + C + "cat//" + C + "pt")
                if not cat_pts:
                    cat_pts = ser.findall(".//" + C + "xVal//" + C + "pt")
                cat_map = {}
                for pt in cat_pts:
                    ci = int(pt.attrib.get("idx", len(cat_map)))
                    v = pt.find(C + "v")
                    cat_map[ci] = v.text if (v is not None and v.text is not None) else ""
                if cat_map:
                    categories = [cat_map.get(i, "") for i in range(max(cat_map.keys()) + 1)]

            # Values
            val_pts = ser.findall(".//" + C + "val//" + C + "pt")
            if not val_pts:
                val_pts = ser.findall(".//" + C + "yVal//" + C + "pt")
            val_map = {}
            for pt in val_pts:
                vi = int(pt.attrib.get("idx", len(val_map)))
                v = pt.find(C + "v")
                try:
                    val_map[vi] = float(v.text) if (v is not None and v.text is not None) else 0.0
                except ValueError:
                    val_map[vi] = 0.0
            values = [val_map.get(i, 0.0) for i in range(max(val_map.keys()) + 1)] if val_map else []

            # Series color
            sp_pr = ser.find(C + "spPr")
            ser_fill = self.parse_fill(sp_pr, {}, clr_map)
            color = None
            if ser_fill and ser_fill["type"] == "solid":
                color = ser_fill["color"]
            if not color:
                color = default_palette[idx % len(default_palette)]

            series_list.append({"name": name, "values": values, "color": color})

        return {
            "kind": chart_kind,
            "title": title,
            "categories": categories,
            "series": series_list,
        }

    def parse_table(self, tbl, box, rels, clr_map=None):
        grid = tbl.find(A + "tblGrid")
        col_widths = [emu(gc.attrib.get("w"), 80.0) for gc in grid.findall(A + "gridCol")] if grid is not None else []
        total_cw = sum(col_widths)
        if total_cw > 0 and box["w"] > 0 and abs(total_cw - box["w"]) > 2.0:
            scale = box["w"] / total_cw
            col_widths = [round(cw * scale, 2) for cw in col_widths]
        else:
            col_widths = [round(cw, 2) for cw in col_widths]

        tbl_pr = tbl.find(A + "tblPr")
        first_row = tbl_pr.attrib.get("firstRow") in ("1", "true") if tbl_pr is not None else False
        band_row = tbl_pr.attrib.get("bandRow") in ("1", "true") if tbl_pr is not None else False

        rows = []
        for r_idx, tr in enumerate(tbl.findall(A + "tr")):
            rh = round(emu(tr.attrib.get("h"), 28.0), 2)
            cells = []
            for tc in tr.findall(A + "tc"):
                if tc.attrib.get("hMerge") in ("1", "true") or tc.attrib.get("vMerge") in ("1", "true"):
                    cells.append({"merged": True})
                    continue
                grid_span = int(tc.attrib.get("gridSpan", 1))
                row_span = int(tc.attrib.get("rowSpan", 1))
                tc_pr = tc.find(A + "tcPr")
                fill = self.parse_fill(tc_pr, rels, clr_map)
                if fill is None:
                    if first_row and r_idx == 0:
                        fill = {"type": "solid", "color": "#" + self.theme_colors.get("accent1", "4472C4")}
                    elif band_row and r_idx % 2 == 1:
                        fill = {"type": "solid", "color": "rgba(128,128,128,0.08)"}
                borders = {}
                if tc_pr is not None:
                    for side, tag in (("left", "lnL"), ("right", "lnR"), ("top", "lnT"), ("bottom", "lnB")):
                        ln = tc_pr.find(A + tag)
                        if ln is not None:
                            if ln.find(A + "noFill") is not None:
                                borders[side] = None
                            else:
                                lf = self.parse_fill(ln, rels, clr_map)
                                if lf and lf["type"] == "solid":
                                    borders[side] = {"color": lf["color"], "width": round(max(0.5, emu(ln.attrib.get("w"), 1.0)), 2)}
                tx_body = tc.find(A + "txBody")
                text = self.parse_tx_body(tx_body, rels, clr_map)
                if text and tc_pr is not None:
                    if "marL" in tc_pr.attrib:
                        text["lIns"] = round(emu(tc_pr.attrib["marL"], 6.0), 2)
                    if "marR" in tc_pr.attrib:
                        text["rIns"] = round(emu(tc_pr.attrib["marR"], 6.0), 2)
                    if "marT" in tc_pr.attrib:
                        text["tIns"] = round(emu(tc_pr.attrib["marT"], 4.0), 2)
                    if "marB" in tc_pr.attrib:
                        text["bIns"] = round(emu(tc_pr.attrib["marB"], 4.0), 2)
                    if "anchor" in tc_pr.attrib:
                        text["anchor"] = tc_pr.attrib["anchor"]
                cells.append({
                    "gridSpan": grid_span,
                    "rowSpan": row_span,
                    "fill": fill,
                    "borders": borders,
                    "text": text,
                })
            rows.append({"height": rh, "cells": cells})

        return {
            "type": "table",
            "x": round(box["x"], 2),
            "y": round(box["y"], 2),
            "w": round(box["w"], 2),
            "h": round(box["h"], 2),
            "colWidths": col_widths,
            "rows": rows,
        }

    def collect_placeholders(self, root, clr_map=None):
        """Extract placeholder xfrm & lstStyle keyed by (type, idx) and type."""
        ph_map = {}
        if root is None:
            return ph_map
        sp_tree = root.find(".//" + P + "cSld/" + P + "spTree")
        if sp_tree is None:
            return ph_map
        for sp in sp_tree.findall(P + "sp"):
            ph = sp.find(".//" + P + "nvSpPr/" + P + "nvPr/" + P + "ph")
            if ph is None:
                continue
            ptype = ph.attrib.get("type", "body")
            pidx = ph.attrib.get("idx", "")
            sp_pr = sp.find(P + "spPr")
            xfrm = self.parse_xfrm(sp_pr.find(A + "xfrm") if sp_pr is not None else None)
            tx = sp.find(P + "txBody")
            levels = self.parse_list_style_levels(tx.find(A + "lstStyle") if tx is not None else None, clr_map)
            entry = {"xfrm": xfrm, "levels": levels}
            if pidx:
                ph_map[("idx", pidx)] = entry
            if ptype not in ph_map:
                ph_map[("type", ptype)] = entry
        return ph_map

    def parse_shape_tree(self, sp_tree, rels, clr_map, ph_map=None, skip_placeholders=False, tx_transform=None):
        items = []
        if sp_tree is None:
            return items

        def map_box(box):
            if not tx_transform or box is None:
                return box
            ox, oy, sx, sy, cx, cy = tx_transform
            return {
                "x": ox + (box["x"] - cx) * sx,
                "y": oy + (box["y"] - cy) * sy,
                "w": box["w"] * sx,
                "h": box["h"] * sy,
                "rot": box["rot"],
                "flipH": box["flipH"],
                "flipV": box["flipV"],
            }

        for el in sp_tree:
            tag = el.tag

            if tag == P + "grpSp":
                grp_pr = el.find(P + "grpSpPr")
                xfrm_el = grp_pr.find(A + "xfrm") if grp_pr is not None else None
                box = self.parse_xfrm(xfrm_el)
                if box is None:
                    continue
                box = map_box(box)
                ch_off = xfrm_el.find(A + "chOff")
                ch_ext = xfrm_el.find(A + "chExt")
                cx = emu(ch_off.attrib.get("x")) if ch_off is not None else 0.0
                cy = emu(ch_off.attrib.get("y")) if ch_off is not None else 0.0
                cw = emu(ch_ext.attrib.get("cx")) if ch_ext is not None else box["w"]
                ch = emu(ch_ext.attrib.get("cy")) if ch_ext is not None else box["h"]
                sx = (box["w"] / cw) if cw > 0 else 1.0
                sy = (box["h"] / ch) if ch > 0 else 1.0
                sub = self.parse_shape_tree(el, rels, clr_map, ph_map, skip_placeholders, (box["x"], box["y"], sx, sy, cx, cy))
                items.extend(sub)

            elif tag == P + "sp":
                ph = el.find(".//" + P + "nvSpPr/" + P + "nvPr/" + P + "ph")
                if skip_placeholders and ph is not None:
                    continue
                ph_type = ph.attrib.get("type", "body") if ph is not None else None
                ph_idx = ph.attrib.get("idx", "") if ph is not None else ""
                ph_info = None
                if ph is not None and ph_map:
                    ph_info = ph_map.get(("idx", ph_idx)) or ph_map.get(("type", ph_type))

                sp_pr = el.find(P + "spPr")
                style_el = el.find(P + "style")
                box = self.parse_xfrm(sp_pr.find(A + "xfrm") if sp_pr is not None else None)
                if box is None and ph_info and ph_info.get("xfrm"):
                    box = dict(ph_info["xfrm"])
                if box is None:
                    continue
                box = map_box(box)

                prst_el = sp_pr.find(A + "prstGeom") if sp_pr is not None else None
                prst = prst_el.attrib.get("prst", "rect") if prst_el is not None else "rect"
                av_vals = {}
                if prst_el is not None:
                    av_lst = prst_el.find(A + "avLst")
                    if av_lst is not None:
                        for gd in av_lst.findall(A + "gd"):
                            name = gd.attrib.get("name")
                            fmla = gd.attrib.get("fmla", "")
                            if name and fmla.startswith("val "):
                                try:
                                    av_vals[name] = float(fmla[4:])
                                except ValueError:
                                    pass
                cust_path = self.parse_cust_geom(sp_pr, box["w"], box["h"])

                fill = self.parse_fill(sp_pr, rels, clr_map)
                if fill is None and style_el is not None:
                    fref = style_el.find(A + "fillRef")
                    if fref is not None and fref.attrib.get("idx", "0") != "0":
                        c = self.resolve_color(fref, clr_map)
                        if c:
                            fill = {"type": "solid", "color": c}

                line = self.parse_line(sp_pr, style_el, rels, clr_map)
                shadow = self.parse_shadow(sp_pr, clr_map)
                tx_body = el.find(P + "txBody")
                text = self.parse_tx_body(tx_body, rels, clr_map, style_el, ph_type, ph_info["levels"] if ph_info else None)

                # Skip completely invisible empty shapes
                has_text = bool(text and text.get("plainText"))
                has_fill = bool(fill and fill.get("type") != "none")
                if not has_text and not has_fill and not line and not cust_path:
                    continue

                item = {
                    "type": "shape",
                    "prst": prst,
                    "x": round(box["x"], 2),
                    "y": round(box["y"], 2),
                    "w": round(box["w"], 2),
                    "h": round(box["h"], 2),
                }
                if abs(box["rot"]) > 0.05:
                    item["rot"] = round(box["rot"], 2)
                if box["flipH"]:
                    item["flipH"] = True
                if box["flipV"]:
                    item["flipV"] = True
                if av_vals:
                    item["av"] = av_vals
                if cust_path:
                    item["custPath"] = cust_path
                if has_fill:
                    item["fill"] = fill
                if line:
                    item["line"] = line
                if shadow:
                    item["shadow"] = shadow
                if text:
                    item["text"] = text
                if ph_type:
                    item["phType"] = ph_type
                cnv = el.find(".//" + P + "nvSpPr/" + P + "cNvPr")
                if cnv is not None:
                    if "id" in cnv.attrib:
                        item["shapeId"] = cnv.attrib["id"]
                    if "name" in cnv.attrib:
                        item["shapeName"] = cnv.attrib["name"]
                items.append(item)

            elif tag == P + "cxnSp":
                sp_pr = el.find(P + "spPr")
                style_el = el.find(P + "style")
                box = self.parse_xfrm(sp_pr.find(A + "xfrm") if sp_pr is not None else None)
                if box is None:
                    continue
                box = map_box(box)
                prst_el = sp_pr.find(A + "prstGeom") if sp_pr is not None else None
                prst = prst_el.attrib.get("prst", "line") if prst_el is not None else "line"
                line = self.parse_line(sp_pr, style_el, rels, clr_map)
                if not line:
                    line = {"color": "#666666", "width": 1.0, "dash": "solid", "headEnd": "none", "tailEnd": "none"}
                item = {
                    "type": "line",
                    "prst": prst,
                    "x": round(box["x"], 2),
                    "y": round(box["y"], 2),
                    "w": round(box["w"], 2),
                    "h": round(box["h"], 2),
                    "line": line,
                }
                if abs(box["rot"]) > 0.05:
                    item["rot"] = round(box["rot"], 2)
                if box["flipH"]:
                    item["flipH"] = True
                if box["flipV"]:
                    item["flipV"] = True
                cnv = el.find(".//" + P + "nvCxnSpPr/" + P + "cNvPr")
                if cnv is not None:
                    if "id" in cnv.attrib:
                        item["shapeId"] = cnv.attrib["id"]
                    if "name" in cnv.attrib:
                        item["shapeName"] = cnv.attrib["name"]
                items.append(item)

            elif tag == P + "pic":
                sp_pr = el.find(P + "spPr")
                box = self.parse_xfrm(sp_pr.find(A + "xfrm") if sp_pr is not None else None)
                if box is None:
                    continue
                box = map_box(box)
                bf = el.find(P + "blipFill")
                blip = bf.find(A + "blip") if bf is not None else None
                if blip is None:
                    continue
                rid = blip.attrib.get(R + "embed")
                if not rid or rid not in rels:
                    continue
                fname = self.export_media(rels[rid]["target"])
                if not fname:
                    continue

                alpha = 1.0
                am = blip.find(A + "alphaModFix")
                if am is not None and "amt" in am.attrib:
                    try:
                        alpha = max(0.0, min(1.0, float(am.attrib["amt"]) / 100000.0))
                    except ValueError:
                        pass

                crop = None
                sr = bf.find(A + "srcRect")
                if sr is not None and sr.attrib:
                    crop = {
                        k: round(float(sr.attrib.get(k, 0)) / 100000.0, 4)
                        for k in ("l", "t", "r", "b")
                    }

                prst_el = sp_pr.find(A + "prstGeom") if sp_pr is not None else None
                prst = prst_el.attrib.get("prst", "rect") if prst_el is not None else "rect"
                line = self.parse_line(sp_pr, None, rels, clr_map)
                shadow = self.parse_shadow(sp_pr, clr_map)

                item = {
                    "type": "image",
                    "media": fname,
                    "prst": prst,
                    "x": round(box["x"], 2),
                    "y": round(box["y"], 2),
                    "w": round(box["w"], 2),
                    "h": round(box["h"], 2),
                }
                if alpha < 0.999:
                    item["alpha"] = round(alpha, 3)
                if crop and any(abs(v) > 0.0001 for v in crop.values()):
                    item["crop"] = crop
                if abs(box["rot"]) > 0.05:
                    item["rot"] = round(box["rot"], 2)
                if box["flipH"]:
                    item["flipH"] = True
                if box["flipV"]:
                    item["flipV"] = True
                if line:
                    item["line"] = line
                if shadow:
                    item["shadow"] = shadow
                cnv = el.find(".//" + P + "nvPicPr/" + P + "cNvPr")
                if cnv is not None:
                    if "id" in cnv.attrib:
                        item["shapeId"] = cnv.attrib["id"]
                    if "name" in cnv.attrib:
                        item["shapeName"] = cnv.attrib["name"]
                items.append(item)

            elif tag == P + "graphicFrame":
                xfrm_el = el.find(P + "xfrm")
                box = self.parse_xfrm(xfrm_el)
                if box is None:
                    continue
                box = map_box(box)
                cnv = el.find(".//" + P + "nvGraphicFramePr/" + P + "cNvPr")
                meta_extra = {}
                if cnv is not None:
                    if "id" in cnv.attrib:
                        meta_extra["shapeId"] = cnv.attrib["id"]
                    if "name" in cnv.attrib:
                        meta_extra["shapeName"] = cnv.attrib["name"]
                tbl = el.find(".//" + A + "tbl")
                if tbl is not None:
                    t_item = self.parse_table(tbl, box, rels, clr_map)
                    t_item.update(meta_extra)
                    items.append(t_item)
                    continue
                chart_ref = el.find(".//" + C + "chart")
                if chart_ref is not None:
                    rid = chart_ref.attrib.get(R + "id")
                    if rid and rid in rels:
                        chart_data = self.parse_chart(rels[rid]["target"], clr_map)
                        if chart_data:
                            c_item = {
                                "type": "chart",
                                "x": round(box["x"], 2),
                                "y": round(box["y"], 2),
                                "w": round(box["w"], 2),
                                "h": round(box["h"], 2),
                                "chart": chart_data,
                            }
                            c_item.update(meta_extra)
                            items.append(c_item)

        return items

    def parse_background(self, root, rels, clr_map):
        if root is None:
            return None
        bg = root.find(".//" + P + "cSld/" + P + "bg")
        if bg is None:
            return None
        bg_pr = bg.find(P + "bgPr")
        if bg_pr is not None:
            fill = self.parse_fill(bg_pr, rels, clr_map)
            if fill:
                return fill
        bg_ref = bg.find(P + "bgRef")
        if bg_ref is not None:
            c = self.resolve_color(bg_ref, clr_map)
            if c:
                return {"type": "solid", "color": c}
        return None

    def parse_notes(self, notes_part):
        root = self.read_xml(notes_part)
        if root is None:
            return ""
        lines = []
        for sp in root.findall(".//" + P + "spTree/" + P + "sp"):
            ph = sp.find(".//" + P + "nvPr/" + P + "ph")
            if ph is not None and ph.attrib.get("type") == "sldNum":
                continue
            tx = sp.find(P + "txBody")
            if tx is None:
                continue
            for p in tx.findall(A + "p"):
                txt = "".join(t.text or "" for t in p.findall(".//" + A + "t"))
                if txt.strip():
                    lines.append(txt.strip())
        return "\n".join(lines)

    def parse(self):
        pres_root = self.read_xml("ppt/presentation.xml")
        if pres_root is None:
            raise ValueError("Invalid PPTX: missing ppt/presentation.xml")

        sld_sz = pres_root.find(P + "sldSz")
        if sld_sz is not None:
            self.slide_w = round(emu(sld_sz.attrib.get("cx"), 1280.0), 2)
            self.slide_h = round(emu(sld_sz.attrib.get("cy"), 720.0), 2)

        pres_rels = self.read_rels("ppt/presentation.xml")

        # Parse first theme & slideMaster
        for rinfo in pres_rels.values():
            if rinfo["type"].endswith("/theme") and rinfo["target"]:
                self.parse_theme(rinfo["target"])
                break

        for rinfo in pres_rels.values():
            if rinfo["type"].endswith("/slideMaster") and rinfo["target"]:
                m_root = self.read_xml(rinfo["target"])
                m_rels = self.read_rels(rinfo["target"])
                for mr in m_rels.values():
                    if mr["type"].endswith("/theme") and mr["target"]:
                        self.parse_theme(mr["target"])
                        break
                if m_root is not None:
                    cm = m_root.find(P + "clrMap")
                    if cm is not None:
                        for k, v in cm.attrib.items():
                            self.clr_map[k] = v
                    txs = m_root.find(P + "txStyles")
                    if txs is not None:
                        for key, tag in (("title", "titleStyle"), ("body", "bodyStyle"), ("other", "otherStyle")):
                            self.master_tx_styles[key] = self.parse_list_style_levels(txs.find(P + tag), self.clr_map)
                break

        # Collect slides in presentation order
        sld_id_lst = pres_root.find(P + "sldIdLst")
        slide_parts = []
        if sld_id_lst is not None:
            for sid in sld_id_lst.findall(P + "sldId"):
                rid = sid.attrib.get(R + "id")
                if rid and rid in pres_rels and pres_rels[rid]["target"]:
                    slide_parts.append(pres_rels[rid]["target"])

        slides = []
        for idx, s_part in enumerate(slide_parts, start=1):
            s_root = self.read_xml(s_part)
            if s_root is None:
                continue
            s_rels = self.read_rels(s_part)

            layout_part = None
            notes_part = None
            for rinfo in s_rels.values():
                if rinfo["type"].endswith("/slideLayout"):
                    layout_part = rinfo["target"]
                elif rinfo["type"].endswith("/notesSlide"):
                    notes_part = rinfo["target"]

            layout_root = self.read_xml(layout_part) if layout_part else None
            layout_rels = self.read_rels(layout_part) if layout_part else {}

            master_part = None
            for rinfo in layout_rels.values():
                if rinfo["type"].endswith("/slideMaster"):
                    master_part = rinfo["target"]
                    break
            master_root = self.read_xml(master_part) if master_part else None
            master_rels = self.read_rels(master_part) if master_part else {}

            clr_map = dict(self.clr_map)
            for root_candidate in (master_root, layout_root, s_root):
                if root_candidate is None:
                    continue
                cm_ovr = root_candidate.find(".//" + P + "clrMapOvr/" + A + "overrideClrMapping")
                if cm_ovr is not None:
                    for k, v in cm_ovr.attrib.items():
                        clr_map[k] = v

            bg = (
                self.parse_background(s_root, s_rels, clr_map)
                or self.parse_background(layout_root, layout_rels, clr_map)
                or self.parse_background(master_root, master_rels, clr_map)
                or {"type": "solid", "color": "#FFFFFF"}
            )

            # Placeholders inheritance
            ph_map = self.collect_placeholders(master_root, clr_map)
            ph_map.update(self.collect_placeholders(layout_root, clr_map))

            elements = []
            show_master = s_root.attrib.get("showMasterSp", "1") != "0"
            if show_master:
                if master_root is not None:
                    m_tree = master_root.find(".//" + P + "cSld/" + P + "spTree")
                    elements.extend(self.parse_shape_tree(m_tree, master_rels, clr_map, None, skip_placeholders=True))
                if layout_root is not None and layout_root.attrib.get("showMasterSp", "1") != "0":
                    l_tree = layout_root.find(".//" + P + "cSld/" + P + "spTree")
                    elements.extend(self.parse_shape_tree(l_tree, layout_rels, clr_map, None, skip_placeholders=True))

            s_tree = s_root.find(".//" + P + "cSld/" + P + "spTree")
            elements.extend(self.parse_shape_tree(s_tree, s_rels, clr_map, ph_map, skip_placeholders=False))

            notes = self.parse_notes(notes_part) if notes_part else ""

            # Extract slide title & searchable text
            all_texts = []
            title = ""
            best_title_score = -1.0
            for elem in elements:
                if elem["type"] == "shape" and elem.get("text", {}).get("plainText"):
                    pt = elem["text"]["plainText"]
                    all_texts.append(pt)
                    first_line = pt.splitlines()[0].strip()
                    if not first_line:
                        continue
                    if elem.get("phType") in ("title", "ctrTitle") and not title:
                        title = first_line
                        best_title_score = 1e9
                    elif elem["y"] < self.slide_h * 0.35:
                        max_sz = 0.0
                        for para in elem["text"].get("paragraphs", []):
                            for r in para.get("runs", []):
                                max_sz = max(max_sz, r.get("sz", 0.0))
                        score = max_sz - elem["y"] * 0.02
                        if score > best_title_score and len(first_line) <= 120:
                            best_title_score = score
                            title = first_line
                elif elem["type"] == "table":
                    for row in elem.get("rows", []):
                        for cell in row.get("cells", []):
                            ct = (cell.get("text") or {}).get("plainText")
                            if ct:
                                all_texts.append(ct)
                elif elem["type"] == "chart":
                    ct = elem.get("chart", {}).get("title")
                    if ct:
                        all_texts.append(ct)

            slides.append({
                "index": idx,
                "title": title or f"Slide {idx}",
                "background": bg,
                "elements": elements,
                "notes": notes,
                "searchText": "\n".join(all_texts + ([notes] if notes else [])),
            })

        return {
            "filename": os.path.basename(self.pptx_path),
            "width": self.slide_w,
            "height": self.slide_h,
            "slideCount": len(slides),
            "slides": slides,
        }


def main():
    if len(sys.argv) < 3:
        sys.stderr.write("Usage: pptx_parser.py <pptx_path> <media_dir>\n")
        sys.exit(2)
    pptx_path = sys.argv[1]
    media_dir = sys.argv[2]
    parser = PptxParser(pptx_path, media_dir)
    try:
        result = parser.parse()
        sys.stdout.write(json.dumps(result, ensure_ascii=False))
    finally:
        parser.close()


if __name__ == "__main__":
    main()
