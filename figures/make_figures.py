#!/usr/bin/env python3
"""Generate clean, print-ready SVG figures for The "Pro Enough" Guide to Spreadsheets.

Run:
    python3 figures/make_figures.py
"""
from __future__ import annotations

from pathlib import Path

OUT = Path(__file__).resolve().parent

FONT = "system-ui, -apple-system, 'Segoe UI', Roboto, Helvetica, Arial, sans-serif"
MONO = "'SFMono-Regular', Menlo, Consolas, 'Liberation Mono', monospace"
INK = "#0f172a"
SLATE = "#475569"
MUTED = "#64748b"
LIGHT_BG = "#f8fafc"
BORDER = "#cbd5e1"
BLUE = "#2563eb"
BLUE_BG = "#eff6ff"
GREEN = "#16a34a"
GREEN_BG = "#f0fdf4"
RED = "#dc2626"
RED_BG = "#fef2f2"
AMBER = "#d97706"
AMBER_BG = "#fffbeb"


def svg_wrap(w: int, h: int, body: str, defs: str = "") -> str:
    return (
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{w}" height="{h}" '
        f'viewBox="0 0 {w} {h}" role="img" fill="{INK}">\n'
        f"  <defs>\n"
        f"    <style>\n"
        f"      text {{ font-family: {FONT}; }}\n"
        f"      .mono {{ font-family: {MONO}; }}\n"
        f"      .title {{ font-size: 14px; font-weight: 700; fill: {INK}; }}\n"
        f"      .sub {{ font-size: 11px; font-weight: 600; fill: {SLATE}; }}\n"
        f"      .lbl {{ font-size: 11px; font-weight: 600; fill: {INK}; }}\n"
        f"      .sm {{ font-size: 10px; fill: {SLATE}; }}\n"
        f"      .cell {{ font-size: 10.5px; fill: {INK}; }}\n"
        f"    </style>\n"
        f'    <marker id="arr-blue" viewBox="0 0 10 10" refX="8" refY="5" markerWidth="6" markerHeight="6" orient="auto-start-reverse">\n'
        f'      <path d="M 0 1 L 10 5 L 0 9 z" fill="{BLUE}"/>\n'
        f"    </marker>\n"
        f'    <marker id="arr-green" viewBox="0 0 10 10" refX="8" refY="5" markerWidth="6" markerHeight="6" orient="auto-start-reverse">\n'
        f'      <path d="M 0 1 L 10 5 L 0 9 z" fill="{GREEN}"/>\n'
        f"    </marker>\n"
        f'    <marker id="arr-amber" viewBox="0 0 10 10" refX="8" refY="5" markerWidth="6" markerHeight="6" orient="auto-start-reverse">\n'
        f'      <path d="M 0 1 L 10 5 L 0 9 z" fill="{AMBER}"/>\n'
        f"    </marker>\n"
        f'    <marker id="arr-slate" viewBox="0 0 10 10" refX="8" refY="5" markerWidth="6" markerHeight="6" orient="auto-start-reverse">\n'
        f'      <path d="M 0 1 L 10 5 L 0 9 z" fill="{SLATE}"/>\n'
        f"    </marker>\n"
        f'    <marker id="arr-red" viewBox="0 0 10 10" refX="8" refY="5" markerWidth="6" markerHeight="6" orient="auto-start-reverse">\n'
        f'      <path d="M 0 1 L 10 5 L 0 9 z" fill="{RED}"/>\n'
        f"    </marker>\n"
        f"{defs}\n"
        f"  </defs>\n"
        f'  <rect width="{w}" height="{h}" fill="#ffffff" rx="8" stroke="{BORDER}" stroke-width="1"/>\n'
        f"{body}\n"
        f"</svg>\n"
    )


def fig01_grid_anatomy() -> str:
    """Spreadsheet grid anatomy showing Formula Bar, Plain-English Translator, Columns, Rows, Cell, Range, Sheet Tabs."""
    w, h = 760, 410
    p: list[str] = []

    p.append('<text x="20" y="26" class="title">Anatomy of a Spreadsheet Grid (GridBuddy &amp; Beyond)</text>')
    p.append('<text x="20" y="42" class="sm">Every spreadsheet shares the same core landmarks: Name Box, Formula Bar, Columns, Rows, Ranges, and Sheet Tabs.</text>')

    # App chrome frame
    fx, fy, fw, fh = 20, 56, 515, 315
    p.append(f'<rect x="{fx}" y="{fy}" width="{fw}" height="{fh}" rx="6" fill="{LIGHT_BG}" stroke="{BORDER}" stroke-width="1.5"/>')

    # Formula bar row
    p.append(f'<rect x="{fx+8}" y="{fy+8}" width="54" height="24" rx="4" fill="#ffffff" stroke="{BLUE}" stroke-width="1.5"/>')
    p.append(f'<text x="{fx+35}" y="{fy+24}" text-anchor="middle" class="mono" font-size="11" font-weight="700" fill="{BLUE}">D3</text>')
    p.append(f'<rect x="{fx+68}" y="{fy+8}" width="439" height="24" rx="4" fill="#ffffff" stroke="{BORDER}" stroke-width="1"/>')
    p.append(f'<text x="{fx+78}" y="{fy+24}" class="mono" font-size="11" font-weight="700" fill="{SLATE}">fx</text>')
    p.append(f'<text x="{fx+100}" y="{fy+24}" class="mono" font-size="11" font-weight="700" fill="{INK}">=B3*C3</text>')

    # Plain-English translator bar
    p.append(f'<rect x="{fx+8}" y="{fy+38}" width="499" height="22" rx="4" fill="{GREEN_BG}" stroke="{GREEN}" stroke-width="1"/>')
    p.append(f'<text x="{fx+16}" y="{fy+53}" font-size="10.5" font-weight="600" fill="{GREEN}">Plain English: Multiply cell B3 (4) by cell C3 ($12.00) = $48.00</text>')

    # Grid table
    gx, gy = fx + 8, fy + 68
    col_ws = [34, 155, 95, 105, 110]  # row header, A, B, C, D
    headers = ["", "A", "B", "C", "D"]
    row_h = 26

    # Column headers
    cx = gx
    for i, (cw, htxt) in enumerate(zip(col_ws, headers)):
        fill = "#dbeafe" if i == 4 else "#e2e8f0"
        tcol = BLUE if i == 4 else INK
        p.append(f'<rect x="{cx}" y="{gy}" width="{cw}" height="{row_h}" fill="{fill}" stroke="{BORDER}" stroke-width="1"/>')
        p.append(f'<text x="{cx + cw/2}" y="{gy + 17}" text-anchor="middle" font-size="11" font-weight="700" fill="{tcol}">{htxt}</text>')
        cx += cw

    rows_data = [
        ("1", "Class Pizza Party Budget", "", "", ""),
        ("2", "Party Item", "How Many", "Price Each", "Item Total"),
        ("3", "Cheese Pizzas", "4", "$12.00", "$48.00"),
        ("4", "Pepperoni Pizzas", "3", "$14.00", "$42.00"),
        ("5", "Juice Boxes", "5", "$6.00", "$30.00"),
        ("6", "Cupcakes", "2", "$15.00", "$30.00"),
        ("7", "Plates & Napkins", "2", "$5.00", "$10.00"),
    ]

    for r_idx, row in enumerate(rows_data):
        ry = gy + (r_idx + 1) * row_h
        cx = gx
        for c_idx, val in enumerate(row):
            cw = col_ws[c_idx]
            if c_idx == 0:
                fill = "#dbeafe" if r_idx == 2 else "#e2e8f0"
                tcol = BLUE if r_idx == 2 else SLATE
                p.append(f'<rect x="{cx}" y="{ry}" width="{cw}" height="{row_h}" fill="{fill}" stroke="{BORDER}" stroke-width="1"/>')
                p.append(f'<text x="{cx + cw/2}" y="{ry + 17}" text-anchor="middle" font-size="10.5" font-weight="700" fill="{tcol}">{val}</text>')
            else:
                if r_idx == 0:
                    fill = AMBER_BG
                elif r_idx == 1:
                    fill = "#f1f5f9"
                elif c_idx == 4 and r_idx >= 2:
                    fill = GREEN_BG
                else:
                    fill = "#ffffff"
                p.append(f'<rect x="{cx}" y="{ry}" width="{cw}" height="{row_h}" fill="{fill}" stroke="{BORDER}" stroke-width="1"/>')
                align = "end" if c_idx >= 2 and r_idx >= 1 else "start"
                tx = cx + cw - 8 if align == "end" else cx + 7
                fwgt = "700" if r_idx <= 1 else "400"
                escaped_val = val.replace("&", "&amp;")
                p.append(f'<text x="{tx}" y="{ry + 17}" text-anchor="{align}" class="cell" font-weight="{fwgt}">{escaped_val}</text>')
            cx += cw

    # Highlight Range B3:B7 in amber dashed border
    bx = gx + col_ws[0] + col_ws[1]
    by = gy + 3 * row_h
    p.append(f'<rect x="{bx+1}" y="{by+1}" width="{col_ws[2]-2}" height="{5*row_h-2}" fill="{AMBER}" fill-opacity="0.10" stroke="{AMBER}" stroke-width="2" stroke-dasharray="4 3"/>')

    # Highlight Active Cell D3 in crisp blue + fill handle square
    dx = gx + col_ws[0] + col_ws[1] + col_ws[2] + col_ws[3]
    dy = gy + 3 * row_h
    p.append(f'<rect x="{dx}" y="{dy}" width="{col_ws[4]}" height="{row_h}" fill="none" stroke="{BLUE}" stroke-width="2.5"/>')
    p.append(f'<rect x="{dx + col_ws[4] - 5}" y="{dy + row_h - 5}" width="8" height="8" fill="{BLUE}" stroke="#ffffff" stroke-width="1"/>')

    # Sheet tabs at bottom
    ty = gy + 8 * row_h + 10
    p.append(f'<rect x="{gx}" y="{ty}" width="110" height="24" rx="4" fill="#ffffff" stroke="{BLUE}" stroke-width="1.5"/>')
    p.append(f'<text x="{gx+55}" y="{ty+16}" text-anchor="middle" font-size="10.5" font-weight="700" fill="{BLUE}">Party Budget</text>')
    p.append(f'<rect x="{gx+116}" y="{ty}" width="84" height="24" rx="4" fill="#e2e8f0" stroke="{BORDER}" stroke-width="1"/>')
    p.append(f'<text x="{gx+158}" y="{ty+16}" text-anchor="middle" font-size="10" font-weight="600" fill="{SLATE}">+ Add Sheet</text>')
    p.append(f'<text x="{gx+212}" y="{ty+30}" font-size="9.5" fill="{SLATE}">GridBuddy: up to 3 sheets, A1 to CV100</text>')

    # Right-side callout cards
    rx = 550
    callouts = [
        (64, BLUE, BLUE_BG, "1. Name Box &amp; Formula Bar", "Shows active address (D3) and\nthe real formula (=B3*C3) inside."),
        (124, GREEN, GREEN_BG, "2. Plain-English Translator", "GridBuddy translates formulas\ninto everyday English below fx."),
        (184, BLUE, BLUE_BG, "3. Active Cell &amp; Fill Handle", "D3 displays $48.00; drag the tiny\nblue corner square down to copy."),
        (244, AMBER, AMBER_BG, "4. Cell Range (B3:B7)", "Colon means 'through' — five\ncells passed into =SUM(B3:B7)."),
        (304, SLATE, LIGHT_BG, "5. Sheet Tabs", "Keep separate tables organized\n(e.g., Sales and Supplies)."),
    ]
    for cy, col, bg, head, body_txt in callouts:
        p.append(f'<rect x="{rx}" y="{cy}" width="192" height="50" rx="6" fill="{bg}" stroke="{col}" stroke-width="1.2"/>')
        p.append(f'<text x="{rx+10}" y="{cy+17}" font-size="10.5" font-weight="700" fill="{col}">{head}</text>')
        for idx, line in enumerate(body_txt.split("\n")):
            p.append(f'<text x="{rx+10}" y="{cy+31 + idx*13}" class="sm">{line}</text>')

    # Leader arrows from callouts to targets
    p.append(f'<line x1="{rx}" y1="76" x2="{fx+507}" y2="76" stroke="{BLUE}" stroke-width="1.3" marker-end="url(#arr-blue)"/>')
    p.append(f'<line x1="{rx}" y1="142" x2="{fx+507}" y2="108" stroke="{GREEN}" stroke-width="1.3" marker-end="url(#arr-green)"/>')
    p.append(f'<line x1="{rx}" y1="208" x2="{dx+col_ws[4]+4}" y2="{dy+14}" stroke="{BLUE}" stroke-width="1.3" marker-end="url(#arr-blue)"/>')
    p.append(f'<path d="M {rx} 269 L 538 269 L 538 308 L {bx+col_ws[2]+4} 308" fill="none" stroke="{AMBER}" stroke-width="1.3" marker-end="url(#arr-amber)"/>')
    p.append(f'<path d="M {rx} 338 L 538 338 L 538 {ty+12} L {gx+204} {ty+12}" fill="none" stroke="{SLATE}" stroke-width="1.3" marker-end="url(#arr-slate)"/>')

    # Footer note
    p.append('<text x="20" y="394" class="sm">Tip: Click a cell to see its displayed answer on the grid, and look up at the Formula Bar to see the formula doing the work.</text>')

    return svg_wrap(w, h, "\n".join(p))


def fig02_pemdas_xray() -> str:
    """Side-by-side PEMDAS evaluation tree comparing =4*8+3 (35) vs =4*(8+3) (44)."""
    w, h = 760, 355
    p: list[str] = []

    p.append('<text x="20" y="26" class="title">PEMDAS X-Ray: Why One Pair of Parentheses Changes Everything</text>')
    p.append('<text x="20" y="42" class="sm">Scenario: 4 movie tickets at $8 each, plus a $3 snack combo for every ticket. Without parentheses, only one person gets snacks!</text>')

    # Left panel: =4*8+3
    lx, ly, pw, ph = 20, 56, 350, 250
    p.append(f'<rect x="{lx}" y="{ly}" width="{pw}" height="{ph}" rx="8" fill="{RED_BG}" stroke="{RED}" stroke-width="1.5"/>')
    p.append(f'<text x="{lx+pw/2}" y="{ly+24}" text-anchor="middle" font-size="12" font-weight="700" fill="{RED}">Without Parentheses (Bug!)</text>')
    p.append(f'<rect x="{lx+95}" y="{ly+34}" width="160" height="28" rx="5" fill="#ffffff" stroke="{RED}" stroke-width="1.2"/>')
    p.append(f'<text x="{lx+pw/2}" y="{ly+52}" text-anchor="middle" class="mono" font-size="13" font-weight="700" fill="{INK}">=4 * 8 + 3</text>')

    # Step 1 left
    p.append(f'<line x1="{lx+150}" y1="{ly+62}" x2="{lx+128}" y2="{ly+92}" stroke="{RED}" stroke-width="1.5" marker-end="url(#arr-red)"/>')
    p.append(f'<rect x="{lx+30}" y="{ly+94}" width="290" height="44" rx="6" fill="#ffffff" stroke="{BORDER}" stroke-width="1"/>')
    p.append(f'<text x="{lx+42}" y="{ly+112}" font-size="10.5" font-weight="700" fill="{RED}">Step 1 (M - Multiply first): 4 * 8 = 32</text>')
    p.append(f'<text x="{lx+42}" y="{ly+128}" class="mono" font-size="11" fill="{SLATE}">Expression becomes: 32 + 3</text>')

    # Step 2 left
    p.append(f'<line x1="{lx+pw/2}" y1="{ly+138}" x2="{lx+pw/2}" y2="{ly+164}" stroke="{RED}" stroke-width="1.5" marker-end="url(#arr-red)"/>')
    p.append(f'<rect x="{lx+30}" y="{ly+166}" width="290" height="44" rx="6" fill="#ffffff" stroke="{BORDER}" stroke-width="1"/>')
    p.append(f'<text x="{lx+42}" y="{ly+184}" font-size="10.5" font-weight="700" fill="{INK}">Step 2 (A - Add next): 32 + 3 = 35</text>')
    p.append(f'<text x="{lx+42}" y="{ly+200}" class="sm">Result: $35 (3 kids left without snacks)</text>')

    p.append(f'<text x="{lx+pw/2}" y="{ly+234}" text-anchor="middle" font-size="13" font-weight="700" fill="{RED}">Final Answer = 35</text>')

    # Right panel: =4*(8+3)
    rx = 390
    p.append(f'<rect x="{rx}" y="{ly}" width="{pw}" height="{ph}" rx="8" fill="{GREEN_BG}" stroke="{GREEN}" stroke-width="1.5"/>')
    p.append(f'<text x="{rx+pw/2}" y="{ly+24}" text-anchor="middle" font-size="12" font-weight="700" fill="{GREEN}">With Parentheses (Correct!)</text>')
    p.append(f'<rect x="{rx+95}" y="{ly+34}" width="160" height="28" rx="5" fill="#ffffff" stroke="{GREEN}" stroke-width="1.2"/>')
    p.append(f'<text x="{rx+pw/2}" y="{ly+52}" text-anchor="middle" class="mono" font-size="13" font-weight="700" fill="{INK}">=4 * (8 + 3)</text>')

    # Step 1 right
    p.append(f'<line x1="{rx+205}" y1="{ly+62}" x2="{rx+220}" y2="{ly+92}" stroke="{GREEN}" stroke-width="1.5" marker-end="url(#arr-green)"/>')
    p.append(f'<rect x="{rx+30}" y="{ly+94}" width="290" height="44" rx="6" fill="#ffffff" stroke="{BORDER}" stroke-width="1"/>')
    p.append(f'<text x="{rx+42}" y="{ly+112}" font-size="10.5" font-weight="700" fill="{GREEN}">Step 1 (P - Parentheses first): (8 + 3) = 11</text>')
    p.append(f'<text x="{rx+42}" y="{ly+128}" class="mono" font-size="11" fill="{SLATE}">Expression becomes: 4 * 11</text>')

    # Step 2 right
    p.append(f'<line x1="{rx+pw/2}" y1="{ly+138}" x2="{rx+pw/2}" y2="{ly+164}" stroke="{GREEN}" stroke-width="1.5" marker-end="url(#arr-green)"/>')
    p.append(f'<rect x="{rx+30}" y="{ly+166}" width="290" height="44" rx="6" fill="#ffffff" stroke="{BORDER}" stroke-width="1"/>')
    p.append(f'<text x="{rx+42}" y="{ly+184}" font-size="10.5" font-weight="700" fill="{INK}">Step 2 (M - Multiply next): 4 * 11 = 44</text>')
    p.append(f'<text x="{rx+42}" y="{ly+200}" class="sm">Result: $44 (all 4 tickets include snacks)</text>')

    p.append(f'<text x="{rx+pw/2}" y="{ly+234}" text-anchor="middle" font-size="13" font-weight="700" fill="{GREEN}">Final Answer = 44</text>')

    # Bottom PEMDAS priority strip
    by = 318
    steps = [
        ("P", "Parentheses ( )", BLUE),
        ("E", "Exponents ^", BLUE),
        ("M / D", "Multiply &amp; Divide (L to R)", AMBER),
        ("A / S", "Add &amp; Subtract (L to R)", GREEN),
    ]
    sx = 20
    sw = 172
    for i, (code, label, col) in enumerate(steps):
        p.append(f'<rect x="{sx}" y="{by}" width="{sw}" height="24" rx="4" fill="{LIGHT_BG}" stroke="{col}" stroke-width="1.2"/>')
        p.append(f'<text x="{sx+8}" y="{by+16}" font-size="10.5" font-weight="700" fill="{col}">{code}</text>')
        p.append(f'<text x="{sx+48}" y="{by+16}" font-size="10" fill="{INK}">{label}</text>')
        if i < len(steps) - 1:
            p.append(f'<line x1="{sx+sw+2}" y1="{by+12}" x2="{sx+sw+12}" y2="{by+12}" stroke="{SLATE}" stroke-width="1.5" marker-end="url(#arr-slate)"/>')
        sx += sw + 17

    return svg_wrap(w, h, "\n".join(p))


def fig03_reference_anchoring() -> str:
    """4-quadrant diagram showing Relative (B2), Absolute ($B$2), Column-locked ($B2), Row-locked (B$2)."""
    w, h = 760, 412
    p: list[str] = []

    p.append('<text x="20" y="26" class="title">The Four Reference Types: What Happens When You Drag a Formula</text>')
    p.append('<text x="20" y="42" class="sm">A dollar sign ($) is a padlock on whatever immediately follows it. Press F4 (Cmd+T on Mac Excel) to cycle through all four.</text>')

    quads = [
        (20, 56, BLUE, BLUE_BG, "1. Relative:  =B2", "Nothing locked (both shift)", "B2", "C2", "B3", "C3", "Best for row-by-row math (=B2*C2)"),
        (390, 56, RED, RED_BG, "2. Absolute:  =$B$2", "Column &amp; Row locked", "$B$2", "$B$2", "$B$2", "$B$2", "Best for a single tax rate or fee cell"),
        (20, 234, GREEN, GREEN_BG, "3. Column-Locked:  =$B2", "Column B locked, Row shifts", "$B2", "$B2", "$B3", "$B3", "Best for left-side header columns"),
        (390, 234, AMBER, AMBER_BG, "4. Row-Locked:  =B$2", "Row 2 locked, Column shifts", "B$2", "C$2", "B$2", "C$2", "Best for top-row headers &amp; price tiers"),
    ]

    for qx, qy, col, bg, head, sub, tl, tr, bl, br, foot in quads:
        qw, qh = 350, 166
        p.append(f'<rect x="{qx}" y="{qy}" width="{qw}" height="{qh}" rx="8" fill="{bg}" stroke="{col}" stroke-width="1.5"/>')
        p.append(f'<text x="{qx+14}" y="{qy+22}" class="mono" font-size="12" font-weight="700" fill="{col}">{head}</text>')
        p.append(f'<text x="{qx+336}" y="{qy+22}" text-anchor="end" class="sm" font-weight="600">{sub}</text>')

        # 2x2 mini-grid showing Start -> Drag Right / Drag Down
        gx, gy = qx + 28, qy + 34
        cw, ch = 128, 32
        # Labels
        p.append(f'<text x="{gx+cw/2}" y="{gy+10}" text-anchor="middle" font-size="9.5" font-weight="700" fill="{SLATE}">Original Cell</text>')
        p.append(f'<text x="{gx+cw+36+cw/2}" y="{gy+10}" text-anchor="middle" font-size="9.5" font-weight="700" fill="{SLATE}">Dragged 1 Col Right</text>')

        y1 = gy + 15
        y2 = y1 + ch + 18
        x1 = gx
        x2 = gx + cw + 36

        # Boxes
        for bx, by, val, is_orig in [(x1, y1, tl, True), (x2, y1, tr, False), (x1, y2, bl, False), (x2, y2, br, False)]:
            stroke = col if is_orig else BORDER
            sw = "2" if is_orig else "1.2"
            p.append(f'<rect x="{bx}" y="{by}" width="{cw}" height="{ch}" rx="5" fill="#ffffff" stroke="{stroke}" stroke-width="{sw}"/>')
            p.append(f'<text x="{bx+cw/2}" y="{by+20}" text-anchor="middle" class="mono" font-size="12" font-weight="700" fill="{INK}">={val}</text>')

        # Arrows right and down
        p.append(f'<line x1="{x1+cw+4}" y1="{y1+ch/2}" x2="{x2-5}" y2="{y1+ch/2}" stroke="{col}" stroke-width="1.5" marker-end="url(#arr-slate)"/>')
        p.append(f'<line x1="{x1+cw/2}" y1="{y1+ch+2}" x2="{x1+cw/2}" y2="{y2-4}" stroke="{col}" stroke-width="1.5" marker-end="url(#arr-slate)"/>')
        p.append(f'<line x1="{x2+cw/2}" y1="{y1+ch+2}" x2="{x2+cw/2}" y2="{y2-4}" stroke="{col}" stroke-width="1.2" stroke-dasharray="3 2" marker-end="url(#arr-slate)"/>')
        p.append(f'<text x="{x1+cw/2-28}" y="{y1+ch+12}" font-size="9" fill="{SLATE}">Down</text>')

        p.append(f'<text x="{qx+14}" y="{qy+qh-11}" class="sm" font-weight="600">{foot}</text>')

    return svg_wrap(w, h, "\n".join(p))


def fig04_xlookup_anatomy() -> str:
    """Visual diagram of XLOOKUP connecting Order Table to Product Catalog."""
    w, h = 760, 365
    p: list[str] = []

    p.append('<text x="20" y="26" class="title">How XLOOKUP Works: Joining Two Tables Without Brittle Column Numbers</text>')

    # Formula banner with color-coded arguments
    p.append(f'<rect x="20" y="38" width="720" height="46" rx="6" fill="{LIGHT_BG}" stroke="{BORDER}" stroke-width="1.2"/>')
    p.append('<text x="34" y="65" class="mono" font-size="12" font-weight="700" fill="#0f172a">=XLOOKUP(</text>')
    p.append(f'<rect x="106" y="47" width="60" height="24" rx="4" fill="{BLUE_BG}" stroke="{BLUE}" stroke-width="1.2"/>')
    p.append(f'<text x="136" y="63" text-anchor="middle" class="mono" font-size="11" font-weight="700" fill="{BLUE}">[@SKU]</text>')
    p.append('<text x="171" y="65" class="mono" font-size="12" font-weight="700">,</text>')

    p.append(f'<rect x="182" y="47" width="136" height="24" rx="4" fill="{AMBER_BG}" stroke="{AMBER}" stroke-width="1.2"/>')
    p.append(f'<text x="250" y="63" text-anchor="middle" class="mono" font-size="11" font-weight="700" fill="{AMBER}">tblProducts[SKU]</text>')
    p.append('<text x="323" y="65" class="mono" font-size="12" font-weight="700">,</text>')

    p.append(f'<rect x="334" y="47" width="174" height="24" rx="4" fill="{GREEN_BG}" stroke="{GREEN}" stroke-width="1.2"/>')
    p.append(f'<text x="421" y="63" text-anchor="middle" class="mono" font-size="11" font-weight="700" fill="{GREEN}">tblProducts[UnitPrice]</text>')
    p.append('<text x="513" y="65" class="mono" font-size="12" font-weight="700">,</text>')

    p.append(f'<rect x="524" y="47" width="106" height="24" rx="4" fill="{RED_BG}" stroke="{RED}" stroke-width="1.2"/>')
    p.append(f'<text x="577" y="63" text-anchor="middle" class="mono" font-size="11" font-weight="700" fill="{RED}">"Check SKU"</text>')
    p.append('<text x="635" y="65" class="mono" font-size="12" font-weight="700">)</text>')

    # Argument captions under banner
    p.append(f'<text x="136" y="99" text-anchor="middle" font-size="10" font-weight="700" fill="{BLUE}">1. What to look for</text>')
    p.append(f'<text x="250" y="99" text-anchor="middle" font-size="10" font-weight="700" fill="{AMBER}">2. Where to search</text>')
    p.append(f'<text x="421" y="99" text-anchor="middle" font-size="10" font-weight="700" fill="{GREEN}">3. What to return</text>')
    p.append(f'<text x="577" y="99" text-anchor="middle" font-size="10" font-weight="700" fill="{RED}">4. Fallback if missing</text>')

    # Left table: tblOrders
    ox, oy = 20, 118
    p.append(f'<text x="{ox}" y="{oy}" font-size="11.5" font-weight="700" fill="{INK}">Orders Table (tblOrders)</text>')
    ow = [76, 76, 52, 92]
    ohdr = ["OrderID", "SKU", "Qty", "UnitPrice"]
    orows = [
        ("ORD-1001", "LEM-CL", "42", "$3.50"),
        ("ORD-1002", "SNK-PR", "18", "$4.50"),
        ("ORD-1003", "LEM-SB", "35", "$4.25"),
        ("ORD-1099", "LEM-ZZ", "10", "Check SKU"),
    ]
    ty = oy + 10
    cx = ox
    for cw, htxt in zip(ow, ohdr):
        p.append(f'<rect x="{cx}" y="{ty}" width="{cw}" height="26" fill="#e2e8f0" stroke="{BORDER}"/>')
        p.append(f'<text x="{cx+cw/2}" y="{ty+17}" text-anchor="middle" font-size="10.5" font-weight="700">{htxt}</text>')
        cx += cw
    for r_idx, row in enumerate(orows):
        ry = ty + (r_idx + 1) * 28
        cx = ox
        for c_idx, val in enumerate(row):
            cw = ow[c_idx]
            fill = "#ffffff"
            tcol = INK
            if r_idx == 2 and c_idx == 1:
                fill = BLUE_BG
                tcol = BLUE
            elif r_idx == 2 and c_idx == 3:
                fill = GREEN_BG
                tcol = GREEN
            elif r_idx == 3 and c_idx == 3:
                fill = RED_BG
                tcol = RED
            p.append(f'<rect x="{cx}" y="{ry}" width="{cw}" height="28" fill="{fill}" stroke="{BORDER}"/>')
            fwgt = "700" if (r_idx == 2 and c_idx in (1, 3)) or (r_idx == 3 and c_idx == 3) else "400"
            p.append(f'<text x="{cx+cw/2}" y="{ry+18}" text-anchor="middle" class="mono" font-size="10.5" font-weight="{fwgt}" fill="{tcol}">{val}</text>')
            cx += cw

    # Highlight lookup value cell on row 3 (LEM-SB)
    p.append(f'<rect x="{ox+ow[0]}" y="{ty+3*28}" width="{ow[1]}" height="28" fill="none" stroke="{BLUE}" stroke-width="2"/>')
    p.append(f'<rect x="{ox+ow[0]+ow[1]+ow[2]}" y="{ty+3*28}" width="{ow[3]}" height="28" fill="none" stroke="{GREEN}" stroke-width="2"/>')

    # Right table: tblProducts
    px, py = 432, 118
    p.append(f'<text x="{px}" y="{py}" font-size="11.5" font-weight="700" fill="{INK}">Product Catalog (tblProducts)</text>')
    pw_cols = [74, 152, 82]
    phdr = ["SKU", "ProductName", "UnitPrice"]
    prows = [
        ("LEM-CL", "Classic Lemonade", "$3.50"),
        ("LEM-SB", "Strawberry Lemonade", "$4.25"),
        ("LEM-MN", "Mint Limeade", "$4.00"),
        ("SNK-PR", "Soft Pretzel", "$4.50"),
    ]
    cx = px
    for cw, htxt in zip(pw_cols, phdr):
        p.append(f'<rect x="{cx}" y="{ty}" width="{cw}" height="26" fill="#e2e8f0" stroke="{BORDER}"/>')
        p.append(f'<text x="{cx+cw/2}" y="{ty+17}" text-anchor="middle" font-size="10.5" font-weight="700">{htxt}</text>')
        cx += cw
    for r_idx, row in enumerate(prows):
        ry = ty + (r_idx + 1) * 28
        cx = px
        for c_idx, val in enumerate(row):
            cw = pw_cols[c_idx]
            fill = "#ffffff"
            tcol = INK
            if r_idx == 1 and c_idx == 0:
                fill = AMBER_BG
                tcol = AMBER
            elif r_idx == 1 and c_idx == 2:
                fill = GREEN_BG
                tcol = GREEN
            p.append(f'<rect x="{cx}" y="{ry}" width="{cw}" height="28" fill="{fill}" stroke="{BORDER}"/>')
            fwgt = "700" if r_idx == 1 and c_idx in (0, 2) else "400"
            cls = "mono" if c_idx in (0, 2) else "cell"
            p.append(f'<text x="{cx+cw/2}" y="{ry+18}" text-anchor="middle" class="{cls}" font-size="10.5" font-weight="{fwgt}" fill="{tcol}">{val}</text>')
            cx += cw

    # Highlight lookup_array and return_array columns
    p.append(f'<rect x="{px}" y="{ty+26}" width="{pw_cols[0]}" height="{4*28}" fill="none" stroke="{AMBER}" stroke-width="2" stroke-dasharray="4 3"/>')
    p.append(f'<rect x="{px+pw_cols[0]+pw_cols[1]}" y="{ty+26}" width="{pw_cols[2]}" height="{4*28}" fill="none" stroke="{GREEN}" stroke-width="2" stroke-dasharray="4 3"/>')

    # Connecting arrows between tables
    # 1. Lookup arrow from LEM-SB in tblOrders to LEM-SB in tblProducts
    p.append(f'<path d="M {ox+ow[0]+ow[1]/2} {ty+3*28} C {ox+ow[0]+ow[1]/2} 285, 360 198, {px-4} {ty+28+28+14}" fill="none" stroke="{BLUE}" stroke-width="2" marker-end="url(#arr-blue)"/>')
    p.append(f'<rect x="330" y="176" width="84" height="22" rx="4" fill="#ffffff" stroke="{BLUE}" stroke-width="1"/>')
    p.append(f'<text x="372" y="191" text-anchor="middle" font-size="10" font-weight="700" fill="{BLUE}">Match row 2</text>')

    # 2. Return arrow from $4.25 in tblProducts back to UnitPrice in tblOrders
    p.append(f'<path d="M {px+pw_cols[0]+pw_cols[1]+pw_cols[2]/2} {ty+28+28+28} C {px+pw_cols[0]+pw_cols[1]+pw_cols[2]/2} 312, 340 318, {ox+ow[0]+ow[1]+ow[2]+ow[3]/2} {ty+3*28+30}" fill="none" stroke="{GREEN}" stroke-width="2" marker-end="url(#arr-green)"/>')
    p.append(f'<rect x="438" y="294" width="128" height="22" rx="4" fill="#ffffff" stroke="{GREEN}" stroke-width="1"/>')
    p.append(f'<text x="502" y="309" text-anchor="middle" font-size="10" font-weight="700" fill="{GREEN}">Returns $4.25 cleanly</text>')

    # Bottom takeaway
    p.append(f'<rect x="20" y="330" width="720" height="24" rx="4" fill="{LIGHT_BG}" stroke="{BORDER}"/>')
    p.append('<text x="32" y="346" class="sm">Why XLOOKUP beats VLOOKUP: defaults to exact match, looks left or right, never breaks when you insert a column, and handles missing keys natively.</text>')

    return svg_wrap(w, h, "\n".join(p))


def fig05_dynamic_array_spill() -> str:
    """Dynamic Array formula living in F2 spilling cleanly vs #SPILL! obstruction."""
    w, h = 760, 340
    p: list[str] = []

    p.append('<text x="20" y="26" class="title">Dynamic Arrays: One Formula in F2 Spills an Entire Live Table</text>')
    p.append('<text x="20" y="42" class="sm">Modern Excel &amp; Google Sheets let one formula return many rows and columns automatically — as long as the landing zone is empty.</text>')

    # Left panel: Clean Spill
    lx, ly, lw, lh = 20, 56, 405, 265
    p.append(f'<rect x="{lx}" y="{ly}" width="{lw}" height="{lh}" rx="8" fill="{BLUE_BG}" stroke="{BLUE}" stroke-width="1.5"/>')
    p.append(f'<text x="{lx+14}" y="{ly+22}" font-size="12" font-weight="700" fill="{BLUE}">A. Clean Spill Range (F2:I5)</text>')
    p.append(f'<rect x="{lx+14}" y="{ly+32}" width="377" height="26" rx="4" fill="#ffffff" stroke="{BLUE}" stroke-width="1"/>')
    p.append(f'<text x="{lx+22}" y="{ly+49}" class="mono" font-size="10.2" font-weight="700" fill="{INK}">F2: =SORT(FILTER(A2:D19, C2:C19="Park"), 4, -1)</text>')

    # Mini grid F1:I5
    gx, gy = lx + 14, ly + 70
    cws = [28, 86, 84, 72, 106]
    hdrs = ["", "F", "G", "H", "I"]
    cx = gx
    for cw, htxt in zip(cws, hdrs):
        p.append(f'<rect x="{cx}" y="{gy}" width="{cw}" height="22" fill="#e2e8f0" stroke="{BORDER}"/>')
        p.append(f'<text x="{cx+cw/2}" y="{gy+15}" text-anchor="middle" font-size="10" font-weight="700">{htxt}</text>')
        cx += cw

    srows = [
        ("1", "OrderID", "SKU", "Location", "Qty (Desc)"),
        ("2", "ORD-1013", "LEM-SB", "Park", "62"),
        ("3", "ORD-1007", "LEM-CL", "Park", "55"),
        ("4", "ORD-1014", "LEM-MN", "Park", "45"),
        ("5", "ORD-1001", "LEM-CL", "Park", "42"),
    ]
    for r_idx, row in enumerate(srows):
        ry = gy + (r_idx + 1) * 26
        cx = gx
        for c_idx, val in enumerate(row):
            cw = cws[c_idx]
            if c_idx == 0:
                fill = "#e2e8f0"
            elif r_idx == 0:
                fill = "#f1f5f9"
            elif r_idx == 1 and c_idx == 1:
                fill = "#dbeafe"
            else:
                fill = "#ffffff"
            p.append(f'<rect x="{cx}" y="{ry}" width="{cw}" height="26" fill="{fill}" stroke="{BORDER}"/>')
            fwgt = "700" if (r_idx == 0 or (r_idx == 1 and c_idx == 1)) else "400"
            cls = "mono" if (r_idx >= 1 and c_idx >= 1) else "cell"
            p.append(f'<text x="{cx+cw/2}" y="{ry+17}" text-anchor="middle" class="{cls}" font-size="10" font-weight="{fwgt}">{val}</text>')
            cx += cw

    # Blue spill border around F2:I5
    p.append(f'<rect x="{gx+cws[0]}" y="{gy+22+26}" width="{sum(cws[1:])}" height="{4*26}" fill="none" stroke="{BLUE}" stroke-width="2.5"/>')
    p.append(f'<text x="{lx+14}" y="{ly+242}" class="sm">Formula lives ONLY in F2. Cells F3:I5 show grayed-out ghost formulas.</text>')
    p.append(f'<text x="{lx+14}" y="{ly+256}" class="sm">Reference the whole dynamic result anywhere using <tspan class="mono" font-weight="700" fill="{BLUE}">=SUM(I2#)</tspan>.</text>')

    # Right panel: #SPILL! error
    rx, rw = 442, 298
    p.append(f'<rect x="{rx}" y="{ly}" width="{rw}" height="{lh}" rx="8" fill="{RED_BG}" stroke="{RED}" stroke-width="1.5"/>')
    p.append(f'<text x="{rx+14}" y="{ly+22}" font-size="12" font-weight="700" fill="{RED}">B. What Triggers #SPILL!</text>')
    p.append(f'<text x="{rx+14}" y="{ly+40}" class="sm">Something is parked in the landing zone (cell G4).</text>')

    rgx, rgy = rx + 14, ly + 56
    rcws = [24, 82, 82, 82]
    rhdrs = ["", "F", "G", "H"]
    cx = rgx
    for cw, htxt in zip(rcws, rhdrs):
        p.append(f'<rect x="{cx}" y="{rgy}" width="{cw}" height="22" fill="#e2e8f0" stroke="{BORDER}"/>')
        p.append(f'<text x="{cx+cw/2}" y="{rgy+15}" text-anchor="middle" font-size="10" font-weight="700">{htxt}</text>')
        cx += cw

    erows = [
        ("1", "OrderID", "SKU", "Location"),
        ("2", "#SPILL!", "", ""),
        ("3", "", "", ""),
        ("4", "", "My Note", ""),
        ("5", "", "", ""),
    ]
    for r_idx, row in enumerate(erows):
        ry = rgy + (r_idx + 1) * 26
        cx = rgx
        for c_idx, val in enumerate(row):
            cw = rcws[c_idx]
            fill = "#e2e8f0" if c_idx == 0 else ("#f1f5f9" if r_idx == 0 else "#ffffff")
            tcol = INK
            if r_idx == 1 and c_idx == 1:
                fill = "#fee2e2"
                tcol = RED
            elif r_idx == 3 and c_idx == 2:
                fill = AMBER_BG
                tcol = AMBER
            p.append(f'<rect x="{cx}" y="{ry}" width="{cw}" height="26" fill="{fill}" stroke="{BORDER}"/>')
            fwgt = "700" if val in ("#SPILL!", "My Note") or r_idx == 0 else "400"
            p.append(f'<text x="{cx+cw/2}" y="{ry+17}" text-anchor="middle" class="mono" font-size="10" font-weight="{fwgt}" fill="{tcol}">{val}</text>')
            cx += cw

    # Dashed spill outline + blocker highlight
    p.append(f'<rect x="{rgx+rcws[0]}" y="{rgy+22+26}" width="{sum(rcws[1:])}" height="{4*26}" fill="none" stroke="{RED}" stroke-width="2" stroke-dasharray="5 3"/>')
    p.append(f'<rect x="{rgx+rcws[0]+rcws[1]}" y="{rgy+22+3*26}" width="{rcws[2]}" height="26" fill="none" stroke="{AMBER}" stroke-width="2.5"/>')

    p.append(f'<text x="{rx+14}" y="{ly+224}" font-size="10.5" font-weight="700" fill="{RED}">Fix in 2 seconds:</text>')
    p.append(f'<text x="{rx+14}" y="{ly+240}" class="sm">1. Click #SPILL! to see the dashed outline.</text>')
    p.append(f'<text x="{rx+14}" y="{ly+255}" class="sm">2. Delete or move "My Note" in G4.</text>')

    return svg_wrap(w, h, "\n".join(p))


def fig06_pivottable_anatomy() -> str:
    """Visual diagram mapping raw tidy rows -> PivotTable Field Wells -> Summarized PivotTable."""
    w, h = 760, 390
    p: list[str] = []

    p.append('<text x="20" y="26" class="title">PivotTable Anatomy: Turning Tidy Rows Into an Instant Executive Summary</text>')
    p.append('<text x="20" y="42" class="sm">Drop columns into four wells (Filters, Rows, Columns, Values) and Excel/Sheets aggregates hundreds or thousands of rows with zero formulas.</text>')

    # Left: Raw tidy table
    lx, ly = 20, 60
    p.append(f'<text x="{lx}" y="{ly}" font-size="11" font-weight="700" fill="{INK}">1. Tidy Source Table (tblOrders — 18 rows)</text>')
    cols = [60, 56, 54, 58]
    hdrs = ["Month", "Location", "Category", "Profit"]
    rows = [
        ("Jan", "Park", "Bev", "$111.30"),
        ("Jan", "Park", "Snack", "$55.80"),
        ("Jan", "Market", "Bev", "$108.50"),
        ("Feb", "Park", "Bev", "$145.75"),
        ("Feb", "Campus", "Snack", "$72.00"),
        ("Mar", "Market", "Bev", "$185.50"),
        ("...", "...", "...", "..."),
    ]
    ty = ly + 10
    cx = lx
    for cw, htxt in zip(cols, hdrs):
        p.append(f'<rect x="{cx}" y="{ty}" width="{cw}" height="24" fill="#e2e8f0" stroke="{BORDER}"/>')
        p.append(f'<text x="{cx+cw/2}" y="{ty+16}" text-anchor="middle" font-size="9.5" font-weight="700">{htxt}</text>')
        cx += cw
    for r_idx, row in enumerate(rows):
        ry = ty + 24 + r_idx * 24
        cx = lx
        for c_idx, val in enumerate(row):
            cw = cols[c_idx]
            p.append(f'<rect x="{cx}" y="{ry}" width="{cw}" height="24" fill="#ffffff" stroke="{BORDER}"/>')
            p.append(f'<text x="{cx+cw/2}" y="{ry+16}" text-anchor="middle" font-size="9.5" fill="{INK}">{val}</text>')
            cx += cw

    # Middle: 4 Pivot Field Wells
    mx, my = 278, 60
    p.append(f'<text x="{mx}" y="{my}" font-size="11" font-weight="700" fill="{INK}">2. PivotTable Field Wells</text>')
    wells = [
        (mx, my + 14, AMBER, AMBER_BG, "FILTERS / SLICERS", "Category (All / Bev / Snack)"),
        (mx, my + 74, BLUE, BLUE_BG, "ROWS (Down Left Side)", "Location (Park, Market, Campus)"),
        (mx, my + 134, GREEN, GREEN_BG, "COLUMNS (Across Top)", "Month (Jan, Feb, Mar)"),
        (mx, my + 194, RED, RED_BG, "VALUES (The Math)", "Sum of GrossProfit"),
    ]
    for wx, wy, col, bg, label, chip in wells:
        p.append(f'<rect x="{wx}" y="{wy}" width="174" height="50" rx="6" fill="{bg}" stroke="{col}" stroke-width="1.3"/>')
        p.append(f'<text x="{wx+10}" y="{wy+17}" font-size="9.5" font-weight="700" fill="{col}">{label}</text>')
        p.append(f'<rect x="{wx+8}" y="{wy+23}" width="158" height="20" rx="4" fill="#ffffff" stroke="{BORDER}"/>')
        p.append(f'<text x="{wx+14}" y="{wy+37}" font-size="9.5" font-weight="600" fill="{INK}">{chip}</text>')

    # Arrows Raw -> Wells -> Output
    p.append(f'<line x1="{lx+sum(cols)+4}" y1="168" x2="{mx-6}" y2="168" stroke="{SLATE}" stroke-width="2" marker-end="url(#arr-slate)"/>')
    p.append(f'<line x1="{mx+178}" y1="168" x2="478" y2="168" stroke="{SLATE}" stroke-width="2" marker-end="url(#arr-slate)"/>')

    # Right: Resulting PivotTable
    rx, ry0 = 486, 60
    p.append(f'<text x="{rx}" y="{ry0}" font-size="11" font-weight="700" fill="{INK}">3. Live PivotTable Output</text>')

    # Slicer bar above table
    p.append(f'<rect x="{rx}" y="{ry0+14}" width="254" height="30" rx="5" fill="{AMBER_BG}" stroke="{AMBER}" stroke-width="1.2"/>')
    p.append(f'<text x="{rx+10}" y="{ry0+33}" font-size="10" font-weight="700" fill="{AMBER}">Slicer: Category</text>')
    for idx, tag in enumerate(["All", "Beverage", "Snack"]):
        bx = rx + 106 + idx * 48
        bg = AMBER if idx == 0 else "#ffffff"
        tc = "#ffffff" if idx == 0 else INK
        p.append(f'<rect x="{bx}" y="{ry0+20}" width="44" height="18" rx="3" fill="{bg}" stroke="{AMBER}"/>')
        p.append(f'<text x="{bx+22}" y="{ry0+32}" text-anchor="middle" font-size="9" font-weight="700" fill="{tc}">{tag}</text>')

    # Pivot grid
    pt_y = ry0 + 54
    pcws = [62, 48, 48, 48, 48]
    phdrs = ["Location", "Jan", "Feb", "Mar", "Total"]
    prows = [
        ("Park", "$167", "$270", "$325", "$762"),
        ("Market", "$165", "$183", "$285", "$632"),
        ("Campus", "$150", "$199", "$231", "$580"),
        ("Grand Tot", "$482", "$652", "$840", "$1,974"),
    ]
    cx = rx
    for i, (cw, htxt) in enumerate(zip(pcws, phdrs)):
        fill = GREEN_BG if 1 <= i <= 3 else "#e2e8f0"
        tcol = GREEN if 1 <= i <= 3 else INK
        p.append(f'<rect x="{cx}" y="{pt_y}" width="{cw}" height="26" fill="{fill}" stroke="{BORDER}"/>')
        p.append(f'<text x="{cx+cw/2}" y="{pt_y+17}" text-anchor="middle" font-size="9.5" font-weight="700" fill="{tcol}">{htxt}</text>')
        cx += cw
    for r_idx, row in enumerate(prows):
        ry = pt_y + 26 + r_idx * 28
        cx = rx
        for c_idx, val in enumerate(row):
            cw = pcws[c_idx]
            if r_idx == 3:
                fill = "#f1f5f9"
                tcol = INK
            elif c_idx == 0:
                fill = BLUE_BG
                tcol = BLUE
            elif c_idx == 4:
                fill = "#f8fafc"
                tcol = INK
            else:
                fill = "#ffffff"
                tcol = RED if r_idx == 0 and c_idx == 3 else INK
            p.append(f'<rect x="{cx}" y="{ry}" width="{cw}" height="28" fill="{fill}" stroke="{BORDER}"/>')
            fwgt = "700" if (r_idx == 3 or c_idx in (0, 4)) else "400"
            p.append(f'<text x="{cx+cw/2}" y="{ry+18}" text-anchor="middle" font-size="9.5" font-weight="{fwgt}" fill="{tcol}">{val}</text>')
            cx += cw

    # Exact cents note
    p.append(f'<text x="{rx}" y="{pt_y+154}" class="sm">Displayed rounded to nearest dollar ($1,973.80 exact).</text>')
    p.append(f'<text x="{rx}" y="{pt_y+169}" class="sm">Right-click -&gt; Refresh after adding new rows to tblOrders.</text>')

    # Bottom golden rule banner
    p.append(f'<rect x="20" y="338" width="720" height="36" rx="6" fill="{LIGHT_BG}" stroke="{BLUE}" stroke-width="1.2"/>')
    p.append(f'<text x="34" y="354" font-size="10.5" font-weight="700" fill="{BLUE}">Golden Rule of Tidy Source Data:</text>')
    p.append('<text x="216" y="354" class="sm">One header row at the top, one record per row, no merged cells, no blank spacer rows,</text>')
    p.append('<text x="34" y="368" class="sm">and no hand-typed subtotals inside the raw table. Keep it tidy and PivotTables become effortless.</text>')

    return svg_wrap(w, h, "\n".join(p))


def fig07_spreadsheet_vs_db_decision() -> str:
    """Progression ladder: GridBuddy -> Excel/Sheets Power User -> Databases."""
    w, h = 760, 345
    p: list[str] = []

    p.append('<text x="20" y="26" class="title">The Right Tool for the Job: GridBuddy &#8594; Excel / Sheets &#8594; Databases</text>')
    p.append('<text x="20" y="42" class="sm">Being "pro enough" means knowing both how to push spreadsheets far — and when a problem has outgrown them.</text>')

    tiers = [
        (
            20, GREEN, GREEN_BG,
            "STAGE 1: GRIDBUDDY",
            "Learn &amp; Everyday Math",
            [
                "Zero-stress sandbox (3 sheets, 100x100)",
                "PEMDAS X-Ray &amp; Plain-English bar",
                "42 Math, Geometry &amp; Stats functions",
                "Friendly errors (Can't / 0, Loop!)",
                "Instant SVG charts &amp; CSV export",
            ],
            "Use for: classes, budgets, quick math",
        ),
        (
            274, BLUE, BLUE_BG,
            "STAGE 2: EXCEL / SHEETS",
            "Power-User Analysis &amp; Models",
            [
                "Structured Tables &amp; XLOOKUP joins",
                "Dynamic Arrays (FILTER, SORT, UNIQUE)",
                "PivotTables, Slicers &amp; Power Query",
                "What-If Analysis, Goal Seek &amp; Finance",
                "Comfortable up to ~100k–500k rows",
            ],
            "Use for: ops dashboards, planning, BI",
        ),
        (
            528, AMBER, AMBER_BG,
            "STAGE 3: DATABASES",
            "SQLite, PostgreSQL &amp; Apps",
            [
                "Millions to billions of rows reliably",
                "Simultaneous multi-user safe writes",
                "Strict data types &amp; foreign keys",
                "Audit logs, permissions &amp; backups",
                "Feed clean extracts back into Excel!",
            ],
            "Use for: production systems &amp; teams",
        ),
    ]

    ty, tw, th = 60, 212, 224
    for tx, col, bg, head, sub, bullets, foot in tiers:
        p.append(f'<rect x="{tx}" y="{ty}" width="{tw}" height="{th}" rx="8" fill="{bg}" stroke="{col}" stroke-width="1.6"/>')
        p.append(f'<rect x="{tx}" y="{ty}" width="{tw}" height="44" rx="8" fill="{col}"/>')
        p.append(f'<rect x="{tx}" y="{ty+30}" width="{tw}" height="14" fill="{col}"/>')
        p.append(f'<text x="{tx+tw/2}" y="{ty+19}" text-anchor="middle" font-size="11" font-weight="700" fill="#ffffff">{head}</text>')
        p.append(f'<text x="{tx+tw/2}" y="{ty+35}" text-anchor="middle" font-size="10" fill="#f8fafc">{sub}</text>')

        by = ty + 64
        for b in bullets:
            p.append(f'<circle cx="{tx+13}" cy="{by-3.5}" r="2.5" fill="{col}"/>')
            p.append(f'<text x="{tx+22}" y="{by}" font-size="10" fill="{INK}">{b}</text>')
            by += 24

        p.append(f'<line x1="{tx+10}" y1="{ty+th-30}" x2="{tx+tw-10}" y2="{ty+th-30}" stroke="{col}" stroke-opacity="0.35"/>')
        p.append(f'<text x="{tx+tw/2}" y="{ty+th-12}" text-anchor="middle" font-size="9.5" font-weight="700" fill="{col}">{foot}</text>')

    # Connecting arrows between stages
    p.append(f'<line x1="234" y1="172" x2="270" y2="172" stroke="{SLATE}" stroke-width="2" marker-end="url(#arr-slate)"/>')
    p.append(f'<line x1="488" y1="172" x2="524" y2="172" stroke="{SLATE}" stroke-width="2" marker-end="url(#arr-slate)"/>')

    # Bottom graduation triggers
    p.append(f'<rect x="20" y="298" width="352" height="34" rx="5" fill="{LIGHT_BG}" stroke="{BLUE}" stroke-width="1"/>')
    p.append(f'<text x="30" y="313" font-size="10" font-weight="700" fill="{BLUE}">Graduate from GridBuddy &#8594; Excel/Sheets when:</text>')
    p.append('<text x="30" y="326" class="sm">You need IF logic, XLOOKUP joins, PivotTables, dates, or &gt;100 rows.</text>')

    p.append(f'<rect x="388" y="298" width="352" height="34" rx="5" fill="{LIGHT_BG}" stroke="{AMBER}" stroke-width="1"/>')
    p.append(f'<text x="398" y="313" font-size="10" font-weight="700" fill="{AMBER}">Graduate from Excel &#8594; Database when:</text>')
    p.append('<text x="398" y="326" class="sm">Multiple people overwrite rows, file lags, or bad types break billing.</text>')

    return svg_wrap(w, h, "\n".join(p))


FIGURES = {
    "fig01_grid_anatomy.svg": fig01_grid_anatomy,
    "fig02_pemdas_xray.svg": fig02_pemdas_xray,
    "fig03_reference_anchoring.svg": fig03_reference_anchoring,
    "fig04_xlookup_anatomy.svg": fig04_xlookup_anatomy,
    "fig05_dynamic_array_spill.svg": fig05_dynamic_array_spill,
    "fig06_pivottable_anatomy.svg": fig06_pivottable_anatomy,
    "fig07_spreadsheet_vs_db_decision.svg": fig07_spreadsheet_vs_db_decision,
}


def main() -> None:
    OUT.mkdir(parents=True, exist_ok=True)
    for name, fn in FIGURES.items():
        path = OUT / name
        path.write_text(fn(), encoding="utf-8")
        print(f"Wrote {path.name} ({path.stat().st_size:,} bytes)")


if __name__ == "__main__":
    main()
