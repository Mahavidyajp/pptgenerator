"""Matplotlib diagram generators — produce PNG bytes for embedding into PPT slides."""
import io
import textwrap
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.patches import FancyBboxPatch
from matplotlib.lines import Line2D

# ── Palette ────────────────────────────────────────────────────────────────────
NAVY       = "#1E2761"
STEEL      = "#1A5F9C"
RED_DARK   = "#C0392B"
RED_LIGHT  = "#FADBD8"
AMBER_DARK = "#E67E22"
AMBER_LITE = "#FDEBD0"
GREEN_DARK = "#1E8C45"
GREEN_LITE = "#D5F5E3"
GREY_DARK  = "#4A4A4A"
GREY_MID   = "#7F8C8D"
GREY_LITE  = "#ECF0F1"
WHITE      = "#FFFFFF"


# ─────────────────────────────────────────────────────────────────────────────
# FTA  (Fault Tree Analysis)
# ─────────────────────────────────────────────────────────────────────────────

def _fta_label(node) -> str:
    if isinstance(node, str):
        return node
    return str(node.get("node") or node.get("name") or node.get("label") or "?")


def _fta_subtree_width(node, min_w=2.0) -> float:
    children = node.get("children", []) if isinstance(node, dict) else []
    if not children:
        return min_w
    return sum(_fta_subtree_width(c, min_w) for c in children)


def _fta_layout(node, x_start=0.0, depth=0, level_h=2.2, min_w=2.0):
    children = (node.get("children", []) if isinstance(node, dict) else [])
    children = [c for c in children if c]

    label = _fta_label(node)
    if not children:
        w = min_w
        return {"label": label, "x": x_start + w / 2, "y": -depth * level_h,
                "w": w, "depth": depth, "children": []}

    child_layouts = []
    cx = x_start
    for c in children:
        cw = _fta_subtree_width(c, min_w)
        cl = _fta_layout(c, cx, depth + 1, level_h, min_w)
        child_layouts.append(cl)
        cx += cw

    total_w = sum(_fta_subtree_width(c, min_w) for c in children)
    return {"label": label, "x": x_start + total_w / 2, "y": -depth * level_h,
            "w": total_w, "depth": depth, "children": child_layouts}


def _fta_collect(layout, nodes=None, edges=None):
    if nodes is None:
        nodes, edges = [], []
    nodes.append(layout)
    for c in layout["children"]:
        edges.append((layout["x"], layout["y"], c["x"], c["y"]))
        _fta_collect(c, nodes, edges)
    return nodes, edges


def generate_fta_image(fta_data) -> bytes:
    if not fta_data or not isinstance(fta_data, dict):
        fta_data = {"node": "No FTA Data", "children": []}

    layout = _fta_layout(fta_data, level_h=2.4, min_w=2.2)
    nodes, edges = _fta_collect(layout)

    xs = [n["x"] for n in nodes]
    ys = [n["y"] for n in nodes]
    x_min, x_max = min(xs) - 1.2, max(xs) + 1.2
    y_min, y_max = min(ys) - 1.2, max(ys) + 0.8

    fig_w = max(16, x_max - x_min)
    fig_h = max(9,  y_max - y_min + 1)

    fig, ax = plt.subplots(figsize=(fig_w, fig_h), dpi=100)
    ax.set_xlim(x_min, x_max)
    ax.set_ylim(y_min, y_max)
    ax.axis("off")
    fig.patch.set_facecolor(WHITE)

    # Draw edges
    for (x1, y1, x2, y2) in edges:
        ax.plot([x1, x2], [y1 - 0.28, y2 + 0.28], color="#94A3B8", lw=1.5, zorder=1)

    # Draw nodes
    NODE_W, NODE_H = 1.9, 0.52
    DEPTH_COLORS = [
        (RED_DARK,   WHITE,      "#8B0000"),
        (AMBER_DARK, WHITE,      "#B7770D"),
        (STEEL,      WHITE,      "#145086"),
        (GREY_LITE,  GREY_DARK,  "#BDC3C7"),
    ]

    for n in nodes:
        d = min(n["depth"], len(DEPTH_COLORS) - 1)
        fc, tc, ec = DEPTH_COLORS[d]
        is_leaf = len(n["children"]) == 0
        x, y = n["x"], n["y"]

        if is_leaf and n["depth"] > 0:
            # Rounded oval
            ellipse = mpatches.Ellipse((x, y), NODE_W + 0.2, NODE_H,
                                        facecolor=GREY_LITE, edgecolor="#BDC3C7",
                                        linewidth=1.5, zorder=2)
            ax.add_patch(ellipse)
            txt_color = GREY_DARK
        else:
            rect = FancyBboxPatch((x - NODE_W / 2, y - NODE_H / 2),
                                   NODE_W, NODE_H,
                                   boxstyle="round,pad=0.05",
                                   facecolor=fc, edgecolor=ec,
                                   linewidth=1.5, zorder=2)
            ax.add_patch(rect)
            txt_color = tc

        # Text with wrapping
        lines = textwrap.wrap(n["label"], 22)[:3]
        txt = "\n".join(lines)
        fs = 8.5 if n["depth"] == 0 else 7.5
        fw = "bold" if n["depth"] == 0 else "normal"
        ax.text(x, y, txt, ha="center", va="center", fontsize=fs,
                fontweight=fw, color=txt_color, zorder=3,
                multialignment="center", linespacing=1.2)

    # Legend
    legend_elements = [
        mpatches.Patch(facecolor=RED_DARK,   edgecolor="black", label="Top Event"),
        mpatches.Patch(facecolor=AMBER_DARK, edgecolor="black", label="Intermediate"),
        mpatches.Patch(facecolor=GREY_LITE,  edgecolor="black", label="Root Cause"),
    ]
    ax.legend(handles=legend_elements, loc="lower right", fontsize=8,
              framealpha=0.9, title="Legend", title_fontsize=8)

    ax.set_title("Fault Tree Analysis (FTA)", fontsize=13, fontweight="bold",
                 color=NAVY, pad=10)

    buf = io.BytesIO()
    plt.tight_layout(pad=0.4)
    fig.savefig(buf, format="png", dpi=100, bbox_inches="tight",
                facecolor=WHITE)
    plt.close(fig)
    buf.seek(0)
    return buf.read()


# ─────────────────────────────────────────────────────────────────────────────
# FISHBONE (Ishikawa)
# ─────────────────────────────────────────────────────────────────────────────

CAT_COLORS = {
    "Material":    "#2980B9",
    "Method":      "#8E44AD",
    "Machine":     "#16A085",
    "Man":         "#C0392B",
    "Environment": "#E67E22",
    "Measurement": "#27AE60",
}

TOP_CATS = ["Material", "Method", "Machine"]
BOT_CATS = ["Man", "Environment", "Measurement"]


def generate_fishbone_image(fishbone_data: dict, effect_label: str = "Failure Event") -> bytes:
    if not fishbone_data:
        fishbone_data = {}

    fig, ax = plt.subplots(figsize=(18, 10), dpi=100)
    ax.set_xlim(0, 18)
    ax.set_ylim(0, 10)
    ax.axis("off")
    fig.patch.set_facecolor(WHITE)

    SPINE_Y = 5.0
    SPINE_X1 = 0.8
    SPINE_X2 = 14.5

    # ── Spine ──
    ax.annotate("", xy=(SPINE_X2, SPINE_Y), xytext=(SPINE_X1, SPINE_Y),
                arrowprops=dict(arrowstyle="-|>", color=NAVY, lw=2.5,
                                mutation_scale=20))

    # ── Effect box ──
    effect_box = FancyBboxPatch((SPINE_X2, SPINE_Y - 0.7), 3.2, 1.4,
                                 boxstyle="round,pad=0.1",
                                 facecolor=NAVY, edgecolor="#0A1428", lw=2, zorder=5)
    ax.add_patch(effect_box)
    lines = textwrap.wrap(effect_label, 18)[:2]
    ax.text(SPINE_X2 + 1.6, SPINE_Y, "\n".join(lines),
            ha="center", va="center", fontsize=9, fontweight="bold",
            color=WHITE, zorder=6, multialignment="center")

    # Junction x-positions along spine
    junctions = [3.5, 7.0, 11.0]

    # ── Top branches ──
    for i, cat in enumerate(TOP_CATS):
        jx = junctions[i]
        bx, by = jx - 0.5, SPINE_Y + 2.8
        color = CAT_COLORS.get(cat, STEEL)

        # Branch line
        ax.plot([bx, jx], [by, SPINE_Y], color=color, lw=2, zorder=2)

        # Category label box
        cat_box = FancyBboxPatch((bx - 1.3, by - 0.25), 2.6, 0.5,
                                  boxstyle="round,pad=0.08",
                                  facecolor=color, edgecolor=color, lw=1, zorder=3)
        ax.add_patch(cat_box)
        ax.text(bx, by, cat, ha="center", va="center", fontsize=10,
                fontweight="bold", color=WHITE, zorder=4)

        # Cause text above
        text = fishbone_data.get(cat, "No data")
        lines = textwrap.wrap(text, 28)[:4]
        for li, line in enumerate(lines):
            ax.text(bx, by + 0.55 + li * 0.38, line,
                    ha="center", va="bottom", fontsize=7.5, color=GREY_DARK,
                    zorder=4)

        # Junction dot
        ax.plot(jx, SPINE_Y, "o", color=color, ms=6, zorder=5)

    # ── Bottom branches ──
    for i, cat in enumerate(BOT_CATS):
        jx = junctions[i]
        bx, by = jx - 0.5, SPINE_Y - 2.8
        color = CAT_COLORS.get(cat, STEEL)

        # Branch line
        ax.plot([bx, jx], [by, SPINE_Y], color=color, lw=2, zorder=2)

        # Category label box
        cat_box = FancyBboxPatch((bx - 1.3, by - 0.25), 2.6, 0.5,
                                  boxstyle="round,pad=0.08",
                                  facecolor=color, edgecolor=color, lw=1, zorder=3)
        ax.add_patch(cat_box)
        ax.text(bx, by, cat, ha="center", va="center", fontsize=10,
                fontweight="bold", color=WHITE, zorder=4)

        # Cause text below
        text = fishbone_data.get(cat, "No data")
        lines = textwrap.wrap(text, 28)[:4]
        for li, line in enumerate(reversed(lines)):
            ax.text(bx, by - 0.55 - li * 0.38, line,
                    ha="center", va="top", fontsize=7.5, color=GREY_DARK,
                    zorder=4)

        # Junction dot
        ax.plot(jx, SPINE_Y, "o", color=color, ms=6, zorder=5)

    ax.set_title("Fishbone Cause & Effect Diagram (Ishikawa — 6M)",
                 fontsize=13, fontweight="bold", color=NAVY, pad=8)

    buf = io.BytesIO()
    plt.tight_layout(pad=0.3)
    fig.savefig(buf, format="png", dpi=100, bbox_inches="tight", facecolor=WHITE)
    plt.close(fig)
    buf.seek(0)
    return buf.read()


# ─────────────────────────────────────────────────────────────────────────────
# 5 WHYS
# ─────────────────────────────────────────────────────────────────────────────

def generate_5whys_image(five_whys_data: list) -> bytes:
    if not five_whys_data:
        five_whys_data = []

    # Normalise to list of {root_cause, chain}
    chains = []
    for item in five_whys_data[:3]:
        if isinstance(item, str):
            chains.append({"root_cause": "Root Cause", "chain": [item]})
        elif isinstance(item, dict):
            chains.append(item)

    n_chains = max(len(chains), 1)
    fig_w = 4.5 * n_chains + 1.0
    fig_h = 11

    fig, axes = plt.subplots(1, n_chains, figsize=(fig_w, fig_h), dpi=100)
    if n_chains == 1:
        axes = [axes]
    fig.patch.set_facecolor(WHITE)
    fig.suptitle("5 Why Root Cause Analysis", fontsize=14, fontweight="bold",
                 color=NAVY, y=0.98)

    WHY_COLORS = ["#2980B9", "#1A6FA0", "#145581", "#0E3B62", "#C0392B"]

    for ci, (ax, chain_obj) in enumerate(zip(axes, chains)):
        ax.set_xlim(0, 4)
        ax.set_ylim(-11, 1)
        ax.axis("off")
        ax.set_facecolor(WHITE)

        root_cause = chain_obj.get("root_cause", "Root Cause")
        chain = chain_obj.get("chain", [])

        # Root cause header
        rc_lines = textwrap.wrap(f"Root Cause: {root_cause}", 32)[:2]
        ax.text(2.0, 0.4, "\n".join(rc_lines), ha="center", va="center",
                fontsize=8.5, fontweight="bold", color=NAVY,
                multialignment="center")

        BOX_W, BOX_H = 3.4, 1.35
        GAP = 0.35
        START_Y = -0.3

        steps = chain[:5]
        for j, step in enumerate(steps):
            y_top = START_Y - j * (BOX_H + GAP)
            is_last = (j == len(steps) - 1)
            color = WHY_COLORS[min(j, 4)]
            box_color = RED_DARK if is_last else color
            label_bg = RED_LIGHT if is_last else None

            box = FancyBboxPatch((0.3, y_top - BOX_H), BOX_W, BOX_H,
                                  boxstyle="round,pad=0.08",
                                  facecolor=box_color, edgecolor=box_color,
                                  lw=1.5, alpha=0.92, zorder=2)
            ax.add_patch(box)

            why_label = "Root Cause ✓" if is_last else f"Why {j + 1}"
            ax.text(2.0, y_top - 0.28, why_label,
                    ha="center", va="center", fontsize=8, fontweight="bold",
                    color=WHITE, zorder=3)

            step_lines = textwrap.wrap(step, 34)[:3]
            ax.text(2.0, y_top - 0.72, "\n".join(step_lines),
                    ha="center", va="center", fontsize=7.5, color=WHITE,
                    zorder=3, multialignment="center", linespacing=1.2)

            # Arrow between boxes
            if j < len(steps) - 1:
                arrow_y = y_top - BOX_H - 0.02
                ax.annotate("", xy=(2.0, arrow_y - GAP + 0.06),
                            xytext=(2.0, arrow_y),
                            arrowprops=dict(arrowstyle="-|>", color="#6E6E6E",
                                            lw=1.5, mutation_scale=14))

    buf = io.BytesIO()
    plt.tight_layout(pad=0.8, rect=[0, 0, 1, 0.96])
    fig.savefig(buf, format="png", dpi=100, bbox_inches="tight", facecolor=WHITE)
    plt.close(fig)
    buf.seek(0)
    return buf.read()


# ─────────────────────────────────────────────────────────────────────────────
# FMEA Table
# ─────────────────────────────────────────────────────────────────────────────

def generate_fmea_image(fmea_data: list) -> bytes:
    if not fmea_data:
        fmea_data = []

    columns = ["Component", "Failure Mode", "S", "O", "D", "RPN", "Category"]
    col_widths = [0.20, 0.28, 0.06, 0.06, 0.06, 0.08, 0.26]

    rows = []
    for f in fmea_data:
        rows.append([
            str(f.get("component", "")),
            str(f.get("failure_mode", "")),
            str(f.get("severity", "")),
            str(f.get("occurrence", "")),
            str(f.get("detection", "")),
            str(f.get("rpn", "")),
            str(f.get("category", "")),
        ])

    n_rows = len(rows) + 1  # +1 for header
    fig_h = max(7, 0.5 + n_rows * 0.55)
    fig, ax = plt.subplots(figsize=(18, fig_h), dpi=100)
    ax.axis("off")
    fig.patch.set_facecolor(WHITE)

    table_data = [columns] + rows
    tbl = ax.table(
        cellText=table_data,
        colWidths=col_widths,
        cellLoc="center",
        loc="center",
    )
    tbl.auto_set_font_size(False)
    tbl.set_fontsize(9)

    for (row, col), cell in tbl.get_celld().items():
        cell.set_edgecolor("#CBD5E1")
        cell.set_linewidth(0.8)
        cell.PAD = 0.06

        if row == 0:
            # Header
            cell.set_facecolor(NAVY)
            cell.set_text_props(color=WHITE, fontweight="bold", fontsize=9)
            cell.set_height(0.08)
        else:
            cell.set_height(0.07)
            # Alternating rows
            if row % 2 == 0:
                cell.set_facecolor("#F8FAFC")
            else:
                cell.set_facecolor(WHITE)

            # RPN color coding (column index 5)
            if col == 5:
                try:
                    rpn = int(table_data[row][col])
                    if rpn > 200:
                        cell.set_facecolor(RED_LIGHT)
                        cell.set_text_props(color=RED_DARK, fontweight="bold")
                    elif rpn >= 100:
                        cell.set_facecolor(AMBER_LITE)
                        cell.set_text_props(color=AMBER_DARK, fontweight="bold")
                    else:
                        cell.set_facecolor(GREEN_LITE)
                        cell.set_text_props(color=GREEN_DARK, fontweight="bold")
                except (ValueError, TypeError):
                    pass

            # Left-align first 2 columns
            if col in (0, 1, 6):
                cell.set_text_props(ha="left")
                cell.PAD = 0.04

    ax.set_title("FMEA Risk Scoring  —  S × O × D = RPN",
                 fontsize=12, fontweight="bold", color=NAVY, pad=10)

    # Legend
    legend_patches = [
        mpatches.Patch(facecolor=GREEN_LITE, edgecolor=GREEN_DARK, label="RPN < 100  Low Risk"),
        mpatches.Patch(facecolor=AMBER_LITE, edgecolor=AMBER_DARK, label="RPN 100–200  Moderate"),
        mpatches.Patch(facecolor=RED_LIGHT,  edgecolor=RED_DARK,  label="RPN > 200  Critical"),
    ]
    ax.legend(handles=legend_patches, loc="lower right", fontsize=8,
              framealpha=0.95, ncol=3, bbox_to_anchor=(1.0, -0.05))

    buf = io.BytesIO()
    plt.tight_layout(pad=0.5)
    fig.savefig(buf, format="png", dpi=100, bbox_inches="tight", facecolor=WHITE)
    plt.close(fig)
    buf.seek(0)
    return buf.read()
