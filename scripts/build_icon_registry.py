#!/usr/bin/env python3
"""
Offline Path B Icon Compiler for commercial-pptx-studio.

Compiles curated Tabler Icons (MIT License, @tabler/icons) 24x24 outline SVG paths into
closed pure-fill OOXML <a:custGeom> polygon rings via:
  1. Exact SVG path parsing (M/L/H/V/C/S/Q/T/A/Z incl. W3C SVG 1.1 elliptical arc math)
  2. Round-cap / round-join stroke expansion (Stroke-to-Outline)
  3. Exact 2D Boolean Union (shapely.ops.unary_union) eliminating overlapping-stroke hollow artifacts
  4. Strict Y-down OOXML winding order (CW exteriors, CCW holes -> identical under Non-Zero & Even-Odd fills)

Build-time dependency ONLY (shapely is NOT required at PPTX generation runtime; runtime reads the
precompiled static JSON at registry/icons_custgeom.json).

Usage:
  /path/to/venv/bin/python scripts/build_icon_registry.py \
    /tmp/tabler_pkg/node_modules/@tabler/icons \
    registry/icons_custgeom.json
"""

import json
import math
import os
import re
import sys

from shapely.geometry import LineString, LinearRing, MultiPolygon, Point, Polygon
from shapely.ops import unary_union


CURATED_ICONS = {
    # All 32 legacy ICON_NAMES (100% backward compatible)
    "trend_up": "trending-up",
    "trend_down": "trending-down",
    "target": "target",
    "users": "users",
    "shield": "shield-check",
    "clock": "clock",
    "calendar": "calendar",
    "chart_bar": "chart-bar",
    "chart_pie": "chart-pie",
    "layers": "stack-2",
    "rocket": "rocket",
    "compass": "compass",
    "bulb": "bulb",
    "check": "circle-check",
    "alert": "alert-triangle",
    "globe": "world",
    "briefcase": "briefcase",
    "wallet": "wallet",
    "gear": "settings",
    "flag": "flag",
    "award": "award",
    "link": "link",
    "funnel": "filter",
    "database": "database",
    "sparkle": "sparkles",
    "document": "file-text",
    "message": "message-circle",
    "lock": "lock",
    "star": "star",
    "roadmap": "route",
    "refresh": "refresh",
    "arrow_right": "arrow-right",
    # 40 additional high-frequency commercial / finance / tech / operations / strategy icons
    "chart_line": "chart-line",
    "chart_area": "chart-area-line",
    "chart_donut": "chart-donut",
    "coin": "coin",
    "currency_yen": "currency-yen",
    "currency_dollar": "currency-dollar",
    "calculator": "calculator",
    "receipt": "receipt",
    "building": "building",
    "factory": "building-factory-2",
    "store": "building-store",
    "shopping_cart": "shopping-cart",
    "shopping_bag": "shopping-bag",
    "package": "package",
    "truck": "truck-delivery",
    "cpu": "cpu",
    "cloud": "cloud",
    "server": "server",
    "code": "code",
    "brain": "brain",
    "robot": "robot",
    "bolt": "bolt",
    "flame": "flame",
    "leaf": "leaf",
    "sun": "sun",
    "search": "search",
    "zoom_in": "zoom-in",
    "clipboard_check": "clipboard-check",
    "presentation": "presentation",
    "sitemap": "sitemap",
    "network": "network",
    "scale": "scale",
    "trophy": "trophy",
    "crown": "crown",
    "diamond": "diamond",
    "handshake": "heart-handshake",
    "megaphone": "speakerphone",
    "mail": "mail",
    "phone": "phone",
    "headset": "headset",
}

_CMD_RE = re.compile(r"[MmLlHhVvCcSsQqTtAaZz]")
_NUM_RE = re.compile(r"[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?")


def _sample_cubic(p0, p1, p2, p3, steps=20):
    pts = []
    for i in range(1, steps + 1):
        t = i / steps
        mt = 1.0 - t
        x = mt**3 * p0[0] + 3 * mt**2 * t * p1[0] + 3 * mt * t**2 * p2[0] + t**3 * p3[0]
        y = mt**3 * p0[1] + 3 * mt**2 * t * p1[1] + 3 * mt * t**2 * p2[1] + t**3 * p3[1]
        pts.append((x, y))
    return pts


def _sample_quad(p0, p1, p2, steps=16):
    pts = []
    for i in range(1, steps + 1):
        t = i / steps
        mt = 1.0 - t
        x = mt**2 * p0[0] + 2 * mt * t * p1[0] + t**2 * p2[0]
        y = mt**2 * p0[1] + 2 * mt * t * p1[1] + t**2 * p2[1]
        pts.append((x, y))
    return pts


def _sample_arc(p0, rx, ry, x_rot_deg, large_arc, sweep, p1, max_deg=12.0):
    """Exact W3C SVG 1.1 Appendix F.6.5-F.6.6 endpoint-to-center elliptical arc sampler."""
    x1, y1 = p0
    x2, y2 = p1
    if math.hypot(x2 - x1, y2 - y1) < 1e-9:
        return []
    rx, ry = abs(rx), abs(ry)
    if rx < 1e-9 or ry < 1e-9:
        return [p1]

    phi = math.radians(x_rot_deg % 360.0)
    cos_p, sin_p = math.cos(phi), math.sin(phi)
    dx2, dy2 = (x1 - x2) / 2.0, (y1 - y2) / 2.0
    x1p = cos_p * dx2 + sin_p * dy2
    y1p = -sin_p * dx2 + cos_p * dy2

    # Correct radii if too small
    lam = (x1p**2) / (rx**2) + (y1p**2) / (ry**2)
    if lam > 1.0:
        s = math.sqrt(lam)
        rx *= s
        ry *= s

    rx2, ry2 = rx**2, ry**2
    x1p2, y1p2 = x1p**2, y1p**2
    num = max(0.0, rx2 * ry2 - rx2 * y1p2 - ry2 * x1p2)
    den = rx2 * y1p2 + ry2 * x1p2
    factor = math.sqrt(num / den) if den > 1e-12 else 0.0
    if large_arc == sweep:
        factor = -factor
    cxp = factor * (rx * y1p / ry)
    cyp = factor * (-ry * x1p / rx)

    cx = cos_p * cxp - sin_p * cyp + (x1 + x2) / 2.0
    cy = sin_p * cxp + cos_p * cyp + (y1 + y2) / 2.0

    def _vec_angle(ux, uy, vx, vy):
        dot = ux * vx + uy * vy
        mag = math.hypot(ux, uy) * math.hypot(vx, vy)
        cos_a = max(-1.0, min(1.0, dot / mag if mag > 1e-12 else 1.0))
        ang = math.acos(cos_a)
        if ux * vy - uy * vx < 0:
            ang = -ang
        return ang

    ux, uy = (x1p - cxp) / rx, (y1p - cyp) / ry
    vx, vy = (-x1p - cxp) / rx, (-y1p - cyp) / ry
    theta1 = _vec_angle(1.0, 0.0, ux, uy)
    dtheta = _vec_angle(ux, uy, vx, vy)
    if not sweep and dtheta > 0:
        dtheta -= 2.0 * math.pi
    elif sweep and dtheta < 0:
        dtheta += 2.0 * math.pi

    steps = max(4, int(math.ceil(abs(math.degrees(dtheta)) / max_deg)))
    pts = []
    for i in range(1, steps + 1):
        t = theta1 + dtheta * (i / steps)
        ct, st = math.cos(t), math.sin(t)
        x = cx + cos_p * (rx * ct) - sin_p * (ry * st)
        y = cy + sin_p * (rx * ct) + cos_p * (ry * st)
        pts.append((x, y))
    return pts


def parse_svg_path(d):
    """Parse an SVG path 'd' attribute into a list of (points_list, is_closed) subpaths."""
    subpaths = []
    cur_pts = []
    cx = cy = 0.0
    sx = sy = 0.0
    last_ctrl = None
    last_cmd = None

    i = 0
    n = len(d)

    def _skip_sep():
        nonlocal i
        while i < n and d[i] in " \t\r\n,":
            i += 1

    def _read_num():
        nonlocal i
        _skip_sep()
        m = _NUM_RE.match(d, i)
        if not m:
            raise ValueError(f"Expected number at pos {i} in SVG path: {d[max(0, i-10):i+20]!r}")
        i = m.end()
        return float(m.group(0))

    def _read_flag():
        nonlocal i
        _skip_sep()
        if i >= n or d[i] not in ("0", "1"):
            raise ValueError(f"Expected arc flag 0/1 at pos {i} in SVG path: {d[max(0, i-10):i+20]!r}")
        v = int(d[i])
        i += 1
        return v

    def _has_num():
        _skip_sep()
        return i < n and _NUM_RE.match(d, i) is not None

    cmd = None
    while i < n:
        _skip_sep()
        if i >= n:
            break
        if _CMD_RE.match(d[i]):
            cmd = d[i]
            i += 1
        elif cmd is None:
            raise ValueError(f"Unexpected char at pos {i}: {d[i:]!r}")

        if cmd in ("M", "m"):
            if cur_pts:
                subpaths.append((cur_pts, False))
                cur_pts = []
            x = _read_num()
            y = _read_num()
            if cmd == "m":
                x += cx
                y += cy
            cx, cy = x, y
            sx, sy = x, y
            cur_pts = [(cx, cy)]
            last_ctrl = None
            last_cmd = cmd
            cmd = "L" if cmd == "M" else "l"
            while _has_num():
                x = _read_num()
                y = _read_num()
                if cmd == "l":
                    x += cx
                    y += cy
                cx, cy = x, y
                cur_pts.append((cx, cy))
                last_cmd = cmd
        elif cmd in ("L", "l"):
            while _has_num():
                x = _read_num()
                y = _read_num()
                if cmd == "l":
                    x += cx
                    y += cy
                cx, cy = x, y
                cur_pts.append((cx, cy))
                last_ctrl = None
                last_cmd = cmd
        elif cmd in ("H", "h"):
            while _has_num():
                x = _read_num()
                if cmd == "h":
                    x += cx
                cx = x
                cur_pts.append((cx, cy))
                last_ctrl = None
                last_cmd = cmd
        elif cmd in ("V", "v"):
            while _has_num():
                y = _read_num()
                if cmd == "v":
                    y += cy
                cy = y
                cur_pts.append((cx, cy))
                last_ctrl = None
                last_cmd = cmd
        elif cmd in ("C", "c"):
            while _has_num():
                x1, y1, x2, y2, x, y = (_read_num() for _ in range(6))
                if cmd == "c":
                    x1 += cx; y1 += cy; x2 += cx; y2 += cy; x += cx; y += cy
                cur_pts.extend(_sample_cubic((cx, cy), (x1, y1), (x2, y2), (x, y)))
                last_ctrl = (x2, y2)
                cx, cy = x, y
                last_cmd = cmd
        elif cmd in ("S", "s"):
            while _has_num():
                x2, y2, x, y = (_read_num() for _ in range(4))
                if cmd == "s":
                    x2 += cx; y2 += cy; x += cx; y += cy
                if last_cmd in ("C", "c", "S", "s") and last_ctrl is not None:
                    x1, y1 = 2 * cx - last_ctrl[0], 2 * cy - last_ctrl[1]
                else:
                    x1, y1 = cx, cy
                cur_pts.extend(_sample_cubic((cx, cy), (x1, y1), (x2, y2), (x, y)))
                last_ctrl = (x2, y2)
                cx, cy = x, y
                last_cmd = cmd
        elif cmd in ("Q", "q"):
            while _has_num():
                x1, y1, x, y = (_read_num() for _ in range(4))
                if cmd == "q":
                    x1 += cx; y1 += cy; x += cx; y += cy
                cur_pts.extend(_sample_quad((cx, cy), (x1, y1), (x, y)))
                last_ctrl = (x1, y1)
                cx, cy = x, y
                last_cmd = cmd
        elif cmd in ("T", "t"):
            while _has_num():
                x, y = _read_num(), _read_num()
                if cmd == "t":
                    x += cx; y += cy
                if last_cmd in ("Q", "q", "T", "t") and last_ctrl is not None:
                    x1, y1 = 2 * cx - last_ctrl[0], 2 * cy - last_ctrl[1]
                else:
                    x1, y1 = cx, cy
                cur_pts.extend(_sample_quad((cx, cy), (x1, y1), (x, y)))
                last_ctrl = (x1, y1)
                cx, cy = x, y
                last_cmd = cmd
        elif cmd in ("A", "a"):
            while _has_num():
                rx = _read_num()
                ry = _read_num()
                rot = _read_num()
                large_arc = _read_flag()
                sweep = _read_flag()
                x = _read_num()
                y = _read_num()
                if cmd == "a":
                    x += cx; y += cy
                cur_pts.extend(_sample_arc((cx, cy), rx, ry, rot, large_arc, sweep, (x, y)))
                cx, cy = x, y
                last_ctrl = None
                last_cmd = cmd
        elif cmd in ("Z", "z"):
            if cur_pts:
                if math.hypot(cur_pts[-1][0] - sx, cur_pts[-1][1] - sy) > 1e-6:
                    cur_pts.append((sx, sy))
                subpaths.append((cur_pts, True))
                cur_pts = []
            cx, cy = sx, sy
            last_ctrl = None
            last_cmd = cmd
        else:
            raise ValueError(f"Unsupported SVG path command: {cmd!r}")

    if cur_pts:
        subpaths.append((cur_pts, False))
    return subpaths


def _signed_area_ydown(coords):
    """Positive area = Clockwise in screen (Y-down) coordinates."""
    area = 0.0
    m = len(coords)
    for k in range(m):
        x1, y1 = coords[k]
        x2, y2 = coords[(k + 1) % m]
        area += x1 * y2 - x2 * y1
    return 0.5 * area


def _orient_ring_ydown(coords, want_cw):
    pts = list(coords)
    if len(pts) >= 2 and pts[0] == pts[-1]:
        pts = pts[:-1]
    if len(pts) < 3:
        return None
    area = _signed_area_ydown(pts)
    if abs(area) < 1e-6:
        return None
    is_cw = area > 0
    if is_cw != want_cw:
        pts.reverse()
    # Normalize 24x24 -> integer 0..1000 grid and remove consecutive duplicate points
    flat = []
    prev = None
    for x, y in pts:
        ix = max(0, min(1000, int(round(x / 24.0 * 1000.0))))
        iy = max(0, min(1000, int(round(y / 24.0 * 1000.0))))
        if (ix, iy) != prev:
            flat.extend([ix, iy])
            prev = (ix, iy)
    if len(flat) >= 4 and flat[0] == flat[-2] and flat[1] == flat[-1]:
        flat = flat[:-2]
    return flat if len(flat) >= 6 else None


def compile_tabler_icon(nodes, stroke_width=1.85, quad_segs=10, simplify_tol=0.04):
    """Compile Tabler outline SVG nodes into Path B closed pure-fill OOXML polygon rings."""
    r = stroke_width / 2.0
    stroke_polys = []

    for tag, attrs in nodes:
        if tag != "path" or not attrs.get("d"):
            continue
        for pts, is_closed in parse_svg_path(attrs["d"]):
            # Deduplicate consecutive near-identical points
            dedup = []
            for p in pts:
                if not dedup or math.hypot(p[0] - dedup[-1][0], p[1] - dedup[-1][1]) > 1e-5:
                    dedup.append(p)
            if not dedup:
                continue
            if len(dedup) == 1:
                stroke_polys.append(Point(dedup[0]).buffer(r, quad_segs=quad_segs))
                continue
            # Treat tiny Tabler dot strokes (e.g. M12 17l0 .01) as clean round dots
            total_len = sum(
                math.hypot(dedup[k + 1][0] - dedup[k][0], dedup[k + 1][1] - dedup[k][1])
                for k in range(len(dedup) - 1)
            )
            if total_len < 0.05:
                stroke_polys.append(Point(dedup[0]).buffer(r, quad_segs=quad_segs))
                continue

            loop_closed = is_closed or (
                len(dedup) >= 4 and math.hypot(dedup[0][0] - dedup[-1][0], dedup[0][1] - dedup[-1][1]) < 1e-3
            )
            if loop_closed and len(dedup) >= 3:
                if math.hypot(dedup[0][0] - dedup[-1][0], dedup[0][1] - dedup[-1][1]) > 1e-4:
                    dedup.append(dedup[0])
                geom = LinearRing(dedup).buffer(r, join_style="round", quad_segs=quad_segs)
            else:
                geom = LineString(dedup).buffer(r, cap_style="round", join_style="round", quad_segs=quad_segs)
            if not geom.is_empty:
                stroke_polys.append(geom)

    if not stroke_polys:
        raise ValueError("Icon produced empty geometry")

    merged = unary_union(stroke_polys)
    if not merged.is_valid:
        merged = merged.buffer(0)
    merged = merged.simplify(simplify_tol, preserve_topology=True)
    if not merged.is_valid:
        merged = merged.buffer(0)

    polys = []
    if isinstance(merged, Polygon):
        polys = [merged]
    elif isinstance(merged, MultiPolygon):
        polys = list(merged.geoms)
    else:
        for g in getattr(merged, "geoms", []):
            if isinstance(g, Polygon):
                polys.append(g)

    rings = []
    for poly in polys:
        if poly.area < 0.02:
            continue
        ext = _orient_ring_ydown(poly.exterior.coords, want_cw=True)
        if ext:
            rings.append(ext)
        for interior in poly.interiors:
            if Polygon(interior).area < 0.02:
                continue
            hole = _orient_ring_ydown(interior.coords, want_cw=False)
            if hole:
                rings.append(hole)

    if not rings:
        raise ValueError("Icon produced no valid polygon rings")
    return rings


def main():
    if len(sys.argv) != 3:
        print("Usage: build_icon_registry.py <@tabler/icons dir> <out icons_custgeom.json>", file=sys.stderr)
        sys.exit(2)

    tabler_dir = sys.argv[1]
    out_json = sys.argv[2]

    pkg = json.load(open(os.path.join(tabler_dir, "package.json"), encoding="utf-8"))
    license_text = open(os.path.join(tabler_dir, "LICENSE"), encoding="utf-8").read().strip()
    outline_nodes = json.load(open(os.path.join(tabler_dir, "tabler-nodes-outline.json"), encoding="utf-8"))

    icons_out = {}
    total_rings = 0
    total_pts = 0
    for icon_id, tabler_slug in CURATED_ICONS.items():
        if tabler_slug not in outline_nodes:
            raise KeyError(f"Tabler slug '{tabler_slug}' (for '{icon_id}') not found in tabler-nodes-outline.json")
        rings = compile_tabler_icon(outline_nodes[tabler_slug])
        icons_out[icon_id] = {
            "tabler": tabler_slug,
            "rings": rings,
        }
        total_rings += len(rings)
        total_pts += sum(len(r) // 2 for r in rings)

    payload = {
        "schema_version": "3.0",
        "grid_units": 1000,
        "stroke_width_24px": 1.85,
        "method": "path_b_stroke_to_outline_boolean_union",
        "winding": "y_down_cw_exterior_ccw_hole",
        "source": {
            "package": pkg.get("name", "@tabler/icons"),
            "version": pkg.get("version"),
            "repository": "https://github.com/tabler/tabler-icons",
            "license": pkg.get("license", "MIT"),
            "copyright": "Copyright (c) 2020-2026 Paweł Kuna",
            "license_text": license_text,
        },
        "icons": icons_out,
    }

    os.makedirs(os.path.dirname(os.path.abspath(out_json)), exist_ok=True)
    with open(out_json, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, separators=(",", ":"))

    sz_kb = os.path.getsize(out_json) / 1024.0
    print(
        f"Compiled {len(icons_out)} Tabler Icons (v{payload['source']['version']}, MIT) -> {out_json} "
        f"({sz_kb:.1f} KB, {total_rings} closed rings, avg {total_pts/len(icons_out):.1f} pts/icon)"
    )


if __name__ == "__main__":
    main()
