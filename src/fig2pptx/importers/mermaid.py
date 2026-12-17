"""100% Offline Mermaid (.mmd / .mermaid) -> SceneGraph IR importer & layout engine.

Directly parses Mermaid `flowchart`/`graph` (LR, RL, TD, TB, BT) and `sequenceDiagram`
into native PowerPoint shapes (rect, roundRect, diamond, cylinder, hexagon, circle,
parallelogram), subgraph panels, `classDef`/`style` colors, and bound connectors —
using `fontTools` glyph metrics so Chinese/English labels never overflow or wrap unexpectedly.

If `@mermaid-js/mermaid-cli` (`mmdc`) is installed locally and an unsupported diagram
type (e.g., gantt/mindmap) is encountered, falls back to local `mmdc` -> SVG -> `import_svg`.
"""

from __future__ import annotations

import html
import re
import shutil
import subprocess
import tempfile
from collections import defaultdict
from dataclasses import dataclass, field
from pathlib import Path
from typing import Literal, Optional

from fig2pptx.importers.svg import import_svg
from fig2pptx.ir.schema import (
    CanvasSpec,
    FillStyle,
    SceneEdge,
    SceneGraph,
    SceneNode,
    SourceMeta,
    StrokeStyle,
    TextBlock,
    TextParagraph,
    TextRun,
    normalize_hex_color,
)
from fig2pptx.layout.fonts import FontResolver, default_font_resolver
from fig2pptx.layout.text_metrics import measure_paragraph_px

PortSide = Literal["top", "right", "bottom", "left"]

_FENCE_RE = re.compile(r"```\s*mermaid\s*\n(.*?)```", flags=re.S | re.I)
_BR_RE = re.compile(r"<\s*br\s*/?\s*>", flags=re.I)


def _extract_mermaid_code(raw: str) -> str:
    m = _FENCE_RE.search(raw)
    return m.group(1).strip() if m else raw.strip()


def _parse_css_kv(s: str) -> dict[str, str]:
    out: dict[str, str] = {}
    for part in s.split(","):
        if ":" not in part:
            continue
        k, v = part.split(":", 1)
        out[k.strip().lower()] = v.strip()
    return out


def _clean_mmd_text(raw: str) -> list[str]:
    s = raw.strip()
    if len(s) >= 2 and ((s[0] == '"' and s[-1] == '"') or (s[0] == "'" and s[-1] == "'")):
        s = s[1:-1]
    s = _BR_RE.sub("\n", s).replace("\\n", "\n")
    s = re.sub(r"<[^>]+>", "", s)
    s = html.unescape(s)
    return [ln.strip() for ln in s.splitlines() if ln.strip()] or [s.strip() or " "]


@dataclass
class _MmdNode:
    id: str
    lines: list[str]
    shape: Literal["rect", "roundRect", "pill", "diamond", "cylinder", "circle", "hexagon", "parallelogram"] = "roundRect"
    classes: list[str] = field(default_factory=list)
    inline_style: dict[str, str] = field(default_factory=dict)
    subgraph_id: Optional[str] = None
    order: int = 0


@dataclass
class _MmdEdge:
    src: str
    dst: str
    label: Optional[str] = None
    dashed: bool = False
    thick: bool = False
    start_arrow: Literal["none", "triangle"] = "none"
    end_arrow: Literal["none", "triangle"] = "triangle"


@dataclass
class _MmdSubgraph:
    id: str
    title: str
    node_ids: list[str] = field(default_factory=list)
    style: dict[str, str] = field(default_factory=dict)


# Match node token with optional shape brackets and optional :::className
_NODE_TOKEN_RE = re.compile(
    r"^([A-Za-z0-9_\-\u4e00-\u9fff]+)"
    r"(?:"
    r"(\(\[.*?\]\))"       # 2: ([stadium/pill])
    r"|(\[\(.*?\)\])"      # 3: [(cylinder)]
    r"|(\(\(\(.*?\)\)\))"  # 4: (((double circle)))
    r"|(\(\(.*?\)\))"      # 5: ((circle))
    r"|(\{\{.*?\}\})"      # 6: {{hexagon}}
    r"|(\[/.*?/\])"        # 7: [/parallelogram/]
    r"|(\[.*?\])"          # 8: [rect]
    r"|(\(.*?\))"          # 9: (roundRect)
    r"|(\{.*?\})"          # 10: {diamond}
    r")?"
    r"(?::::([A-Za-z0-9_\-]+))?$"
)

# Edge operator regex supporting:
# <--> , --> , ---> , --- , -.-> , -.- , ==> , ===
# plus inline text `-- text -->`, `-. text .->`, `== text ==>`, and pipe `-->|text|`
_EDGE_SPLIT_RE = re.compile(
    r"\s*("
    r"<--+>"
    r"|--+>\s*\|[^|]*\|"
    r"|-\.+->\s*\|[^|]*\|"
    r"|==+>\s*\|[^|]*\|"
    r"|--\s+[^-=>]+\s+--+>"
    r"|-\.\s+[^.>]+\s+\.->"
    r"|==\s+[^=>]+\s+==+>"
    r"|--+>"
    r"|---+"
    r"|-\.+->"
    r"|-\.-"
    r"|==+>"
    r"|===+"
    r")\s*"
)


def _split_outside_quotes(text: str, sep: str) -> list[str]:
    """Split text by single-char separator only outside double-quoted strings and shape brackets."""
    parts: list[str] = []
    buf: list[str] = []
    in_quote = False
    depth = 0
    for ch in text:
        if in_quote:
            buf.append(ch)
            if ch == '"':
                in_quote = False
            continue
        if ch == '"':
            in_quote = True
            buf.append(ch)
        elif ch in "([{":
            depth += 1
            buf.append(ch)
        elif ch in ")]}":
            depth = max(0, depth - 1)
            buf.append(ch)
        elif ch == sep and depth == 0:
            part = "".join(buf).strip()
            if part:
                parts.append(part)
            buf = []
        else:
            buf.append(ch)
    tail = "".join(buf).strip()
    if tail:
        parts.append(tail)
    return parts


def _split_edges_outside_quotes(line: str) -> list[str]:
    """Split a flowchart statement by edge operators only outside double quotes and shape brackets."""
    # Mask double-quoted/bracketed regions with inert non-whitespace chars of equal length
    # so _EDGE_SPLIT_RE's leading/trailing \s* never swallows label characters,
    # and English apostrophes (e.g. A[User's request]) never break quoting.
    masked = list(line)
    in_quote = False
    depth = 0
    for i, ch in enumerate(line):
        if in_quote:
            masked[i] = "X"
            if ch == '"':
                in_quote = False
            continue
        if ch == '"':
            in_quote = True
            masked[i] = "X"
        elif ch in "([{":
            depth += 1
            masked[i] = "X"
        elif ch in ")]}":
            depth = max(0, depth - 1)
            masked[i] = "X"
        elif depth > 0:
            masked[i] = "X"
    masked_str = "".join(masked)

    tokens: list[str] = []
    last = 0
    for m in _EDGE_SPLIT_RE.finditer(masked_str):
        tokens.append(line[last : m.start()].strip())
        tokens.append(line[m.start(1) : m.end(1)].strip())
        last = m.end()
    tokens.append(line[last:].strip())
    return tokens


def _parse_node_spec(
    token: str,
    nodes: dict[str, _MmdNode],
    current_sg: Optional[_MmdSubgraph],
    counter: list[int],
) -> list[str]:
    """Parse 'A[Label]:::cls' or 'A & B' and register/update _MmdNode."""
    parts = _split_outside_quotes(token, "&")
    ids: list[str] = []
    for part in parts:
        m = _NODE_TOKEN_RE.match(part)
        if not m:
            nid = re.sub(r"[^A-Za-z0-9_\-\u4e00-\u9fff]", "_", part) or f"n_{counter[0]}"
            if nid not in nodes:
                counter[0] += 1
                nodes[nid] = _MmdNode(id=nid, lines=[part], order=counter[0])
            if current_sg and nodes[nid].subgraph_id is None:
                current_sg.node_ids.append(nid)
                nodes[nid].subgraph_id = current_sg.id
            ids.append(nid)
            continue

        nid = m.group(1)
        cls_name = m.group(11)
        shape: Optional[str] = None
        raw_lbl: Optional[str] = None

        if m.group(2):
            shape, raw_lbl = "pill", m.group(2)[2:-2]
        elif m.group(3):
            shape, raw_lbl = "cylinder", m.group(3)[2:-2]
        elif m.group(4):
            shape, raw_lbl = "circle", m.group(4)[3:-3]
        elif m.group(5):
            shape, raw_lbl = "circle", m.group(5)[2:-2]
        elif m.group(6):
            shape, raw_lbl = "hexagon", m.group(6)[2:-2]
        elif m.group(7):
            shape, raw_lbl = "parallelogram", m.group(7)[2:-2]
        elif m.group(8):
            shape, raw_lbl = "rect", m.group(8)[1:-1]
        elif m.group(9):
            shape, raw_lbl = "roundRect", m.group(9)[1:-1]
        elif m.group(10):
            shape, raw_lbl = "diamond", m.group(10)[1:-1]

        if nid not in nodes:
            counter[0] += 1
            nodes[nid] = _MmdNode(
                id=nid,
                lines=_clean_mmd_text(raw_lbl) if raw_lbl is not None else [nid],
                shape=(shape or "roundRect"),  # type: ignore[arg-type]
                order=counter[0],
            )
        else:
            if raw_lbl is not None:
                nodes[nid].lines = _clean_mmd_text(raw_lbl)
            if shape is not None:
                nodes[nid].shape = shape  # type: ignore[assignment]

        if cls_name and cls_name not in nodes[nid].classes:
            nodes[nid].classes.append(cls_name)
        if current_sg and nodes[nid].subgraph_id is None:
            current_sg.node_ids.append(nid)
            nodes[nid].subgraph_id = current_sg.id
        ids.append(nid)
    return ids


def _parse_edge_op(op: str) -> tuple[Optional[str], bool, bool, Literal["none", "triangle"], Literal["none", "triangle"]]:
    s = op.strip()
    label: Optional[str] = None
    if "|" in s:
        pm = re.search(r"\|([^|]*)\|", s)
        if pm:
            label = pm.group(1).strip()
        s = re.sub(r"\|[^|]*\|", "", s).strip()
    else:
        for pat in (
            r"^--\s+(.+?)\s+--+>$",
            r"^-\.\s+(.+?)\s+\.->$",
            r"^==\s+(.+?)\s+==+>$",
        ):
            im = re.match(pat, s)
            if im:
                label = im.group(1).strip()
                break

    dashed = "." in s
    thick = "=" in s
    start_arr: Literal["none", "triangle"] = "triangle" if s.startswith("<") else "none"
    end_arr: Literal["none", "triangle"] = "triangle" if ">" in s else "none"
    return label, dashed, thick, start_arr, end_arr


def _import_flowchart(
    lines: list[str],
    direction: Literal["LR", "RL", "TD", "BT"],
    slide_mode: Literal["16:9", "match"],
    title: str,
    resolver: FontResolver,
) -> SceneGraph:
    nodes: dict[str, _MmdNode] = {}
    edges: list[_MmdEdge] = []
    subgraphs: dict[str, _MmdSubgraph] = {}
    sg_stack: list[_MmdSubgraph] = []
    class_defs: dict[str, dict[str, str]] = {}
    counter = [0]

    for raw_ln in lines:
        ln = raw_ln.strip().rstrip(";")
        if not ln or ln.startswith("%%"):
            continue
        low = ln.lower()
        if low.startswith("direction "):
            continue

        if low.startswith("subgraph "):
            rest = ln[len("subgraph ") :].strip()
            sm = re.match(r"^([A-Za-z0-9_\-]+)\s*\[(.*)\]$", rest)
            if sm:
                sg_id, sg_title = sm.group(1), _clean_mmd_text(sm.group(2))[0]
            else:
                sg_title = _clean_mmd_text(rest)[0]
                sg_id = re.sub(r"[^A-Za-z0-9_\-]", "_", sg_title) or f"sg_{len(subgraphs)+1}"
            sg = subgraphs.setdefault(sg_id, _MmdSubgraph(id=sg_id, title=sg_title))
            sg_stack.append(sg)
            continue

        if low == "end":
            if sg_stack:
                sg_stack.pop()
            continue

        if low.startswith("classdef "):
            parts = ln.split(None, 2)
            if len(parts) >= 3:
                for cname in parts[1].split(","):
                    class_defs[cname.strip()] = _parse_css_kv(parts[2])
            continue

        if low.startswith("class "):
            parts = ln.split(None, 2)
            if len(parts) >= 3:
                targets = [t.strip() for t in parts[1].split(",") if t.strip()]
                cnames = [c.strip() for c in parts[2].split(",") if c.strip()]
                for tid in targets:
                    if tid in nodes:
                        for cn in cnames:
                            if cn not in nodes[tid].classes:
                                nodes[tid].classes.append(cn)
            continue

        if low.startswith("style "):
            parts = ln.split(None, 2)
            if len(parts) >= 3:
                tid = parts[1].strip()
                kv = _parse_css_kv(parts[2])
                if tid in subgraphs:
                    subgraphs[tid].style.update(kv)
                elif tid in nodes:
                    nodes[tid].inline_style.update(kv)
            continue

        if low.startswith(("linkstyle ", "click ")):
            continue

        cur_sg = sg_stack[-1] if sg_stack else None
        tokens = _split_edges_outside_quotes(ln)
        if len(tokens) == 1:
            _parse_node_spec(tokens[0], nodes, cur_sg, counter)
        else:
            prev_ids = _parse_node_spec(tokens[0], nodes, cur_sg, counter)
            for k in range(1, len(tokens) - 1, 2):
                op_str = tokens[k]
                next_ids = _parse_node_spec(tokens[k + 1], nodes, cur_sg, counter)
                lbl, dashed, thick, st_a, en_a = _parse_edge_op(op_str)
                for s_id in prev_ids:
                    for d_id in next_ids:
                        edges.append(
                            _MmdEdge(
                                src=s_id,
                                dst=d_id,
                                label=lbl,
                                dashed=dashed,
                                thick=thick,
                                start_arrow=st_a,
                                end_arrow=en_a,
                            )
                        )
                prev_ids = next_ids

    # Default modern clean palette
    default_palettes = [
        ("#F4F8FF", "#1B69C9", "#0B2F67"),
        ("#F5FAF2", "#2F7A2D", "#205E24"),
        ("#FFF8E7", "#C88800", "#7A4B00"),
    ]
    sg_list = list(subgraphs.keys())

    # 1. Measure exact node dimensions with fontTools
    node_sizes: dict[str, tuple[float, float]] = {}
    node_textblocks: dict[str, TextBlock] = {}
    node_styles: dict[str, tuple[FillStyle, StrokeStyle]] = {}

    for nid, mn in nodes.items():
        eff_style: dict[str, str] = {}
        for cn in mn.classes:
            eff_style.update(class_defs.get(cn, {}))
        eff_style.update(mn.inline_style)

        sg_idx = sg_list.index(mn.subgraph_id) % len(default_palettes) if (mn.subgraph_id in sg_list) else 0
        def_fill, def_stroke, def_text = default_palettes[sg_idx]
        if mn.shape == "diamond":
            def_fill, def_stroke, def_text = "#FFF8E7", "#C88800", "#7A4B00"
        elif mn.shape == "cylinder":
            def_fill, def_stroke, def_text = "#F0F8EE", "#2F7A2D", "#205E24"

        fill_c = normalize_hex_color(eff_style.get("fill", def_fill), fallback=def_fill)
        stroke_c = normalize_hex_color(eff_style.get("stroke", def_stroke), fallback=def_stroke)
        text_c = normalize_hex_color(eff_style.get("color", def_text), fallback=def_text)
        sw = float(re.sub(r"[^0-9.]", "", eff_style.get("stroke-width", "1.8")) or 1.8)
        dashed_node = "stroke-dasharray" in eff_style

        paras = [
            TextParagraph(
                runs=[
                    TextRun(
                        content=l_txt,
                        fontEastAsia="Microsoft YaHei",
                        fontLatin="Microsoft YaHei",
                        fontSizePx=17.0,
                        bold=(idx_l == 0),
                        color=text_c,
                    )
                ],
                align="center",
            )
            for idx_l, l_txt in enumerate(mn.lines)
        ]
        metrics = [measure_paragraph_px(p, resolver=resolver) for p in paras]
        tw = max((m.width_px for m in metrics), default=60.0)
        th = sum((m.height_px for m in metrics), 0.0) + max(0, len(metrics) - 1) * 6.0

        if mn.shape == "diamond":
            bw = max(130.0, tw * 1.85 + 36.0)
            bh = max(78.0, th * 1.85 + 28.0)
        elif mn.shape == "circle":
            d = max(76.0, max(tw, th) * 1.38 + 22.0)
            bw = bh = d
        elif mn.shape in ("hexagon", "parallelogram"):
            bw = max(135.0, tw * 1.38 + 36.0)
            bh = max(62.0, th + 28.0)
        elif mn.shape == "cylinder":
            bw = max(125.0, tw + 36.0)
            bh = max(76.0, th + 38.0)
        else:
            bw = max(130.0, tw + 36.0)
            bh = max(58.0, th + 28.0)

        node_sizes[nid] = (round(bw, 1), round(bh, 1))
        node_textblocks[nid] = TextBlock(
            paragraphs=paras,
            verticalAlign="middle",
            wrap=False,
            insetPx=(6.0, 12.0 if mn.shape == "cylinder" else 4.0, 6.0, 4.0),
        )
        node_styles[nid] = (
            FillStyle(color=fill_c),
            StrokeStyle(
                color=stroke_c,
                widthPx=sw,
                dashArray=[6.0, 4.0] if dashed_node else None,
            ),
        )

    # 2. Cycle-breaking & DAG longest-path rank assignment
    adj: dict[str, list[str]] = defaultdict(list)
    back_edges: set[int] = set()
    visited_state: dict[str, int] = {}  # 0=unvisited, 1=visiting, 2=done

    # Temporary adjacency in declaration order to detect back-edges
    raw_adj: dict[str, list[tuple[str, int]]] = defaultdict(list)
    for idx_e, ed in enumerate(edges):
        raw_adj[ed.src].append((ed.dst, idx_e))

    def dfs(u: str) -> None:
        visited_state[u] = 1
        for v, ei in raw_adj.get(u, []):
            st = visited_state.get(v, 0)
            if st == 1:
                back_edges.add(ei)
            else:
                adj[u].append(v)
                if st == 0:
                    dfs(v)
        visited_state[u] = 2

    for nid in sorted(nodes.keys(), key=lambda k: nodes[k].order):
        if visited_state.get(nid, 0) == 0:
            dfs(nid)

    ranks: dict[str, int] = {nid: 0 for nid in nodes}
    for _ in range(len(nodes) + 1):
        changed = False
        for u, vs in adj.items():
            for v in vs:
                if ranks[v] < ranks[u] + 1:
                    ranks[v] = ranks[u] + 1
                    changed = True
        if not changed:
            break

    max_rank = max(ranks.values(), default=0)
    if direction in ("RL", "BT"):
        ranks = {nid: max_rank - r for nid, r in ranks.items()}

    # Group nodes by rank and sort by subgraph + barycenter to reduce crossings
    rank_buckets: dict[int, list[str]] = defaultdict(list)
    for nid, r in ranks.items():
        rank_buckets[r].append(nid)

    preds: dict[str, list[str]] = defaultdict(list)
    for u, vs in adj.items():
        for v in vs:
            preds[v].append(u)

    for r in range(max_rank + 1):
        bucket = rank_buckets[r]
        if r == 0:
            bucket.sort(key=lambda k: (sg_list.index(nodes[k].subgraph_id) if nodes[k].subgraph_id in sg_list else 999, nodes[k].order))
        else:
            prev_pos = {k: i for r_prev in range(r) for i, k in enumerate(rank_buckets[r_prev])}
            bucket.sort(
                key=lambda k: (
                    sg_list.index(nodes[k].subgraph_id) if nodes[k].subgraph_id in sg_list else 999,
                    sum(prev_pos.get(p, 0) for p in preds[k]) / max(1, len(preds[k])) if preds[k] else nodes[k].order,
                    nodes[k].order,
                )
            )

    # 3. Assign 2D coordinates
    is_horiz = direction in ("LR", "RL")
    rank_gap = 95.0 if is_horiz else 78.0
    sibling_gap = 46.0 if is_horiz else 56.0
    margin_top = 80.0 if subgraphs else 60.0
    margin_side = 60.0

    node_bboxes: dict[str, tuple[float, float, float, float]] = {}

    if is_horiz:
        rank_widths = {
            r: max((node_sizes[nid][0] for nid in rank_buckets[r]), default=120.0)
            for r in range(max_rank + 1)
        }
        col_heights = {
            r: sum(node_sizes[nid][1] for nid in rank_buckets[r]) + max(0, len(rank_buckets[r]) - 1) * sibling_gap
            for r in range(max_rank + 1)
        }
        max_col_h = max(col_heights.values(), default=200.0)
        cur_x = margin_side
        for r in range(max_rank + 1):
            rw = rank_widths[r]
            cur_y = margin_top + (max_col_h - col_heights[r]) * 0.5
            for nid in rank_buckets[r]:
                nw, nh = node_sizes[nid]
                nx = cur_x + (rw - nw) * 0.5
                node_bboxes[nid] = (nx, cur_y, nw, nh)
                cur_y += nh + sibling_gap
            sgs_cur = {nodes[k].subgraph_id for k in rank_buckets[r]}
            sgs_nxt = {nodes[k].subgraph_id for k in rank_buckets.get(r + 1, [])}
            extra_sg_gap = 48.0 if (subgraphs and sgs_nxt and sgs_cur != sgs_nxt) else 0.0
            cur_x += rw + rank_gap + extra_sg_gap
        canvas_w = cur_x - rank_gap + margin_side
        canvas_h = margin_top + max_col_h + (100.0 if back_edges else 60.0)
    else:
        rank_heights = {
            r: max((node_sizes[nid][1] for nid in rank_buckets[r]), default=60.0)
            for r in range(max_rank + 1)
        }
        row_widths = {
            r: sum(node_sizes[nid][0] for nid in rank_buckets[r]) + max(0, len(rank_buckets[r]) - 1) * sibling_gap
            for r in range(max_rank + 1)
        }
        max_row_w = max(row_widths.values(), default=400.0)
        cur_y = margin_top
        for r in range(max_rank + 1):
            rh = rank_heights[r]
            cur_x = margin_side + (max_row_w - row_widths[r]) * 0.5
            for nid in rank_buckets[r]:
                nw, nh = node_sizes[nid]
                ny = cur_y + (rh - nh) * 0.5
                node_bboxes[nid] = (cur_x, ny, nw, nh)
                cur_x += nw + sibling_gap
            cur_y += rh + rank_gap
        canvas_w = margin_side * 2 + max_row_w + (110.0 if back_edges else 0.0)
        canvas_h = cur_y - rank_gap + 60.0

    scene_nodes: list[SceneNode] = []
    scene_edges: list[SceneEdge] = []
    z_cursor = 5

    # 4. Emit subgraph container panels behind nodes
    sg_palettes = [
        ("#FAFCFF", "#8CB4E4", "#0B3A82"),
        ("#FBFEFA", "#8DB489", "#17651E"),
        ("#FFFCF5", "#E0AF4A", "#7A4B00"),
    ]
    for idx_sg, sg in enumerate(subgraphs.values()):
        member_boxes = [node_bboxes[nid] for nid in sg.node_ids if nid in node_bboxes]
        if not member_boxes:
            continue
        min_x = min(b[0] for b in member_boxes) - 22.0
        min_y = min(b[1] for b in member_boxes) - 44.0
        max_x = max(b[0] + b[2] for b in member_boxes) + 22.0
        max_y = max(b[1] + b[3] for b in member_boxes) + 20.0
        canvas_w = max(canvas_w, max_x + 30.0)
        canvas_h = max(canvas_h, max_y + 30.0)

        p_fill, p_stroke, p_text = sg_palettes[idx_sg % len(sg_palettes)]
        fill_c = normalize_hex_color(sg.style.get("fill", p_fill), fallback=p_fill)
        stroke_c = normalize_hex_color(sg.style.get("stroke", p_stroke), fallback=p_stroke)

        scene_nodes.append(
            SceneNode(
                id=f"subgraph_{sg.id}",
                type="roundRect",
                role="panel",
                bbox=(min_x, max(12.0, min_y), max_x - min_x, max_y - max(12.0, min_y)),
                z=z_cursor,
                cornerRadiusPx=12.0,
                fill=FillStyle(color=fill_c),
                stroke=StrokeStyle(color=stroke_c, widthPx=1.5),
                text=TextBlock(
                    paragraphs=[
                        TextParagraph(
                            runs=[
                                TextRun(
                                    content=sg.title,
                                    fontEastAsia="Microsoft YaHei",
                                    fontLatin="Microsoft YaHei",
                                    fontSizePx=16.0,
                                    bold=True,
                                    color=p_text,
                                )
                            ],
                            align="center",
                        )
                    ],
                    verticalAlign="top",
                    wrap=False,
                    insetPx=(8.0, 8.0, 8.0, 4.0),
                ),
                source=SourceMeta(kind="mermaid", sourceId=sg.id, sourceTag="subgraph"),
                editPolicy="native",
            )
        )
        z_cursor += 1

    # 5. Emit nodes
    z_cursor = 50
    for nid, mn in nodes.items():
        bx, by, bw, bh = node_bboxes[nid]
        fill_s, stroke_s = node_styles[nid]
        if mn.shape == "pill":
            ir_type = "roundRect"
            cr: Optional[float] = round(bh * 0.48, 1)
        elif mn.shape == "roundRect":
            ir_type = "roundRect"
            cr = 10.0
        elif mn.shape == "rect":
            ir_type = "roundRect"
            cr = 4.0
        else:
            ir_type = mn.shape
            cr = None

        scene_nodes.append(
            SceneNode(
                id=f"mmd_{nid}",
                type=ir_type,  # type: ignore[arg-type]
                role="node",
                bbox=(bx, by, bw, bh),
                z=z_cursor,
                groupId=f"subgraph_{mn.subgraph_id}" if mn.subgraph_id else None,
                cornerRadiusPx=cr,
                fill=fill_s,
                stroke=stroke_s,
                text=node_textblocks[nid],
                source=SourceMeta(kind="mermaid", sourceId=nid, sourceTag="node"),
                editPolicy="native",
            )
        )
        z_cursor += 1

    # 6. Emit edges (bound straight/orthogonal connectors + clean U-loop for back-edges)
    def port_pt(b: tuple[float, float, float, float], port: PortSide) -> tuple[float, float]:
        x, y, w, h = b
        if port == "top":
            return (x + w * 0.5, y)
        if port == "bottom":
            return (x + w * 0.5, y + h)
        if port == "left":
            return (x, y + h * 0.5)
        return (x + w, y + h * 0.5)

    back_loop_idx = 0
    for idx_e, ed in enumerate(edges):
        if ed.src not in node_bboxes or ed.dst not in node_bboxes:
            continue
        sb = node_bboxes[ed.src]
        db = node_bboxes[ed.dst]

        is_back = idx_e in back_edges
        if is_back:
            back_loop_idx += 1
            if is_horiz:
                fp, tp = "bottom", "bottom"
                p1 = port_pt(sb, fp)
                p2 = port_pt(db, tp)
                loop_y = max(b[1] + b[3] for b in node_bboxes.values()) + 34.0 + (back_loop_idx - 1) * 24.0
                canvas_h = max(canvas_h, loop_y + 40.0)
                pts = [p1, (p1[0], loop_y), (p2[0], loop_y), p2]
            else:
                fp, tp = "right", "right"
                p1 = port_pt(sb, fp)
                p2 = port_pt(db, tp)
                loop_x = max(b[0] + b[2] for b in node_bboxes.values()) + 44.0 + (back_loop_idx - 1) * 28.0
                canvas_w = max(canvas_w, loop_x + 45.0)
                pts = [p1, (loop_x, p1[1]), (loop_x, p2[1]), p2]
            routing: Literal["straight", "elbow"] = "elbow"
            color = "#E01E1E" if ed.dashed else "#1258A6"
        else:
            if is_horiz:
                fp = "right" if direction == "LR" else "left"
                tp = "left" if direction == "LR" else "right"
                p1 = port_pt(sb, fp)
                p2 = port_pt(db, tp)
                if abs(p1[1] - p2[1]) <= 3.0:
                    pts = [p1, p2]
                    routing = "straight"
                else:
                    mx = 0.5 * (p1[0] + p2[0])
                    pts = [p1, (mx, p1[1]), (mx, p2[1]), p2]
                    routing = "elbow"
            else:
                fp = "bottom" if direction == "TD" else "top"
                tp = "top" if direction == "TD" else "bottom"
                p1 = port_pt(sb, fp)
                p2 = port_pt(db, tp)
                if abs(p1[0] - p2[0]) <= 3.0:
                    pts = [p1, p2]
                    routing = "straight"
                else:
                    my = 0.5 * (p1[1] + p2[1])
                    pts = [p1, (p1[0], my), (p2[0], my), p2]
                    routing = "elbow"
            color = "#1258A6"

        scene_edges.append(
            SceneEdge(
                id=f"mmd_edge_{idx_e}",
                fromNode=f"mmd_{ed.src}",
                toNode=f"mmd_{ed.dst}",
                fromPort=fp,
                toPort=tp,
                points=pts,
                routing=routing,
                z=z_cursor,
                stroke=StrokeStyle(
                    color=color,
                    widthPx=3.0 if ed.thick else 2.2,
                    dashArray=[6.0, 4.0] if ed.dashed else None,
                ),
                startArrow=ed.start_arrow,
                endArrow=ed.end_arrow,
                source=SourceMeta(kind="mermaid", sourceId=f"e_{idx_e}", sourceTag="edge"),
                editPolicy="native",
            )
        )
        z_cursor += 1

        if ed.label:
            mid = len(pts) // 2
            mx_pt = 0.5 * (pts[mid - 1][0] + pts[mid][0])
            my_pt = 0.5 * (pts[mid - 1][1] + pts[mid][1])
            para = TextParagraph(
                runs=[
                    TextRun(
                        content=ed.label,
                        fontEastAsia="Microsoft YaHei",
                        fontLatin="Microsoft YaHei",
                        fontSizePx=13.5,
                        bold=True,
                        color=color,
                    )
                ],
                align="center",
            )
            mw = measure_paragraph_px(para, resolver=resolver).width_px
            lw = mw * 1.15 + 14.0
            lh = 24.0
            scene_nodes.append(
                SceneNode(
                    id=f"mmd_edge_{idx_e}_lbl",
                    type="roundRect",
                    role="edge_label",
                    bbox=(mx_pt - lw * 0.5, my_pt - lh * 0.5, lw, lh),
                    z=z_cursor,
                    cornerRadiusPx=6.0,
                    fill=FillStyle(color="#FFFFFF", opacity=0.95),
                    stroke=None,
                    text=TextBlock(paragraphs=[para], verticalAlign="middle", wrap=False, insetPx=(3.0, 1.0, 3.0, 1.0)),
                    source=SourceMeta(kind="mermaid", sourceId=f"e_{idx_e}_lbl", sourceTag="edgeLabel"),
                    editPolicy="native",
                )
            )
            z_cursor += 1

    return SceneGraph(
        schemaVersion="0.1",
        title=title,
        canvas=CanvasSpec(
            width=round(max(600.0, canvas_w), 1),
            height=round(max(360.0, canvas_h), 1),
            unit="px",
            background="#FFFFFF",
            slideMode=slide_mode,
        ),
        nodes=scene_nodes,
        edges=scene_edges,
        metadata={"importer": "mermaid", "diagramType": f"flowchart_{direction}"},
    )


def _import_sequence_diagram(
    lines: list[str],
    slide_mode: Literal["16:9", "match"],
    title: str,
    resolver: FontResolver,
) -> SceneGraph:
    """Offline sequenceDiagram -> native participant headers, lifelines, message arrows & notes."""
    participants: dict[str, str] = {}
    events: list[tuple[str, str, str, str, bool]] = []  # (kind, a, b, text, dashed)

    # Non-greedy participant match so dashed arrows (`-->>`, `-->`, `--x`, `--)`) never lose their first `-`
    msg_re = re.compile(
        r"^([A-Za-z0-9_\u4e00-\u9fff][A-Za-z0-9_\-\u4e00-\u9fff]*?)\s*(-->>|->>|-->|->|--\)|-\)|--x|-x)\s*([A-Za-z0-9_\-\u4e00-\u9fff]+)\s*:\s*(.*)$"
    )
    part_re = re.compile(r"^(?:participant|actor)\s+([A-Za-z0-9_\-\u4e00-\u9fff]+)(?:\s+as\s+(.+))?$", flags=re.I)
    note_re = re.compile(r"^Note\s+(?:over|right of|left of)\s+([^:]+):\s*(.*)$", flags=re.I)

    for raw_ln in lines:
        ln = raw_ln.strip()
        if not ln or ln.startswith("%%"):
            continue
        pm = part_re.match(ln)
        if pm:
            pid = pm.group(1)
            plbl = _clean_mmd_text(pm.group(2))[0] if pm.group(2) else pid
            participants[pid] = plbl
            continue
        nm = note_re.match(ln)
        if nm:
            targets = [t.strip() for t in nm.group(1).split(",") if t.strip()]
            a = targets[0]
            b = targets[-1]
            participants.setdefault(a, a)
            participants.setdefault(b, b)
            events.append(("note", a, b, nm.group(2).strip(), False))
            continue
        mm = msg_re.match(ln)
        if mm:
            src, arrow, dst, txt = mm.group(1), mm.group(2), mm.group(3), mm.group(4).strip()
            participants.setdefault(src, src)
            participants.setdefault(dst, dst)
            events.append(("msg", src, dst, txt, arrow.startswith("--")))

    p_ids = list(participants.keys())
    col_gap = 240.0
    start_x = 120.0
    top_y = 60.0
    box_h = 54.0

    scene_nodes: list[SceneNode] = []
    scene_edges: list[SceneEdge] = []
    col_x: dict[str, float] = {}

    for idx, pid in enumerate(p_ids):
        cx = start_x + idx * col_gap
        col_x[pid] = cx
        lbl = participants[pid]
        para = TextParagraph(
            runs=[
                TextRun(
                    content=lbl,
                    fontEastAsia="Microsoft YaHei",
                    fontLatin="Microsoft YaHei",
                    fontSizePx=17.0,
                    bold=True,
                    color="#0B2F67",
                )
            ],
            align="center",
        )
        mw = measure_paragraph_px(para, resolver=resolver).width_px
        bw = max(140.0, mw + 32.0)
        scene_nodes.append(
            SceneNode(
                id=f"seq_part_{pid}",
                type="roundRect",
                role="node",
                bbox=(cx - bw * 0.5, top_y, bw, box_h),
                z=20 + idx,
                cornerRadiusPx=8.0,
                fill=FillStyle(color="#F4F8FF"),
                stroke=StrokeStyle(color="#1B69C9", widthPx=2.0),
                text=TextBlock(paragraphs=[para], verticalAlign="middle", wrap=False),
                source=SourceMeta(kind="mermaid", sourceId=pid, sourceTag="participant"),
                editPolicy="native",
            )
        )

    cur_y = top_y + box_h + 55.0
    z_cursor = 100
    for idx_ev, (kind, a, b, txt, dashed) in enumerate(events):
        xa, xb = col_x[a], col_x[b]
        if kind == "note":
            para = TextParagraph(
                runs=[TextRun(content=txt, fontEastAsia="Microsoft YaHei", fontLatin="Microsoft YaHei", fontSizePx=14.0, bold=False, color="#7A4B00")],
                align="center",
            )
            mw = measure_paragraph_px(para, resolver=resolver).width_px
            nw = max(abs(xb - xa) + 120.0, mw + 28.0)
            ncx = 0.5 * (xa + xb)
            scene_nodes.append(
                SceneNode(
                    id=f"seq_note_{idx_ev}",
                    type="roundRect",
                    role="note",
                    bbox=(ncx - nw * 0.5, cur_y - 18.0, nw, 40.0),
                    z=z_cursor,
                    cornerRadiusPx=6.0,
                    fill=FillStyle(color="#FFF8E7"),
                    stroke=StrokeStyle(color="#D6981B", widthPx=1.4),
                    text=TextBlock(paragraphs=[para], verticalAlign="middle", wrap=False),
                    source=SourceMeta(kind="mermaid", sourceTag="note"),
                    editPolicy="native",
                )
            )
            z_cursor += 1
            cur_y += 62.0
        else:
            if a == b:
                pts = [(xa, cur_y), (xa + 65.0, cur_y), (xa + 65.0, cur_y + 28.0), (xa, cur_y + 28.0)]
                routing: Literal["straight", "elbow"] = "elbow"
                lbl_x, lbl_y = xa + 72.0, cur_y + 14.0
                step_y = 66.0
            else:
                pts = [(xa, cur_y), (xb, cur_y)]
                routing = "straight"
                lbl_x, lbl_y = 0.5 * (xa + xb), cur_y - 16.0
                step_y = 58.0

            scene_edges.append(
                SceneEdge(
                    id=f"seq_msg_{idx_ev}",
                    points=pts,
                    routing=routing,
                    z=z_cursor,
                    stroke=StrokeStyle(
                        color="#1258A6",
                        widthPx=2.0,
                        dashArray=[6.0, 4.0] if dashed else None,
                    ),
                    endArrow="triangle",
                    source=SourceMeta(kind="mermaid", sourceTag="message"),
                    editPolicy="native",
                )
            )
            z_cursor += 1

            if txt:
                para = TextParagraph(
                    runs=[TextRun(content=txt, fontEastAsia="Microsoft YaHei", fontLatin="Microsoft YaHei", fontSizePx=14.0, bold=True, color="#1258A6")],
                    align="center",
                )
                mw = measure_paragraph_px(para, resolver=resolver).width_px
                lw = mw * 1.12 + 12.0
                scene_nodes.append(
                    SceneNode(
                        id=f"seq_lbl_{idx_ev}",
                        type="text",
                        role="label",
                        bbox=(lbl_x - lw * 0.5, lbl_y - 12.0, lw, 24.0),
                        z=z_cursor,
                        text=TextBlock(paragraphs=[para], verticalAlign="middle", wrap=False),
                        source=SourceMeta(kind="mermaid", sourceTag="messageLabel"),
                        editPolicy="native",
                    )
                )
                z_cursor += 1
            cur_y += step_y

    bottom_y = cur_y + 20.0
    for idx, pid in enumerate(p_ids):
        cx = col_x[pid]
        scene_edges.append(
            SceneEdge(
                id=f"seq_lifeline_{pid}",
                points=[(cx, top_y + box_h), (cx, bottom_y)],
                routing="straight",
                z=5 + idx,
                stroke=StrokeStyle(color="#94A3B8", widthPx=1.5, dashArray=[5.0, 5.0]),
                endArrow="none",
                source=SourceMeta(kind="mermaid", sourceTag="lifeline"),
                editPolicy="native",
            )
        )

    canvas_w = max(600.0, start_x * 2 + max(0, len(p_ids) - 1) * col_gap + 100.0)
    canvas_h = max(360.0, bottom_y + 50.0)
    return SceneGraph(
        schemaVersion="0.1",
        title=title,
        canvas=CanvasSpec(width=canvas_w, height=canvas_h, unit="px", background="#FFFFFF", slideMode=slide_mode),
        nodes=scene_nodes,
        edges=scene_edges,
        metadata={"importer": "mermaid", "diagramType": "sequenceDiagram"},
    )


def import_mermaid(
    path: str | Path,
    slide_mode: Literal["16:9", "match"] = "16:9",
    font_resolver: Optional[FontResolver] = None,
) -> SceneGraph:
    """Import a Mermaid (.mmd / .mermaid / fenced .md) diagram into SceneGraph IR."""
    p = Path(path).resolve()
    code = _extract_mermaid_code(p.read_text(encoding="utf-8", errors="replace"))
    resolver = font_resolver or default_font_resolver()

    raw_lines = [ln.strip() for ln in code.splitlines() if ln.strip() and not ln.strip().startswith("%%")]
    if not raw_lines:
        raise ValueError(f"Empty Mermaid file: {p}")

    # Expand semicolon-delimited statements on header & body lines (e.g. `graph LR; A-->B; B-->C`)
    expanded: list[str] = []
    for rl in raw_lines:
        expanded.extend(_split_outside_quotes(rl, ";"))
    if not expanded:
        raise ValueError(f"Empty Mermaid file: {p}")

    header = expanded[0]
    fm = re.match(r"^(?:flowchart|graph)\s*(TB|TD|BT|RL|LR)?\b(.*)$", header, flags=re.I)
    if fm:
        raw_dir = (fm.group(1) or "TD").upper()
        direction: Literal["LR", "RL", "TD", "BT"] = "TD" if raw_dir == "TB" else raw_dir  # type: ignore[assignment]
        body_lines = expanded[1:]
        trailing = (fm.group(2) or "").strip()
        if trailing:
            body_lines = [trailing, *body_lines]
        scene = _import_flowchart(body_lines, direction=direction, slide_mode=slide_mode, title=p.stem, resolver=resolver)
        scene.metadata["sourceFile"] = str(p)
        return scene

    if re.match(r"^sequenceDiagram\b", header, flags=re.I):
        scene = _import_sequence_diagram(expanded[1:], slide_mode=slide_mode, title=p.stem, resolver=resolver)
        scene.metadata["sourceFile"] = str(p)
        return scene

    # Fallback for exotic Mermaid diagrams (gantt/mindmap/stateDiagram) if local `mmdc` is installed
    mmdc = shutil.which("mmdc")
    if mmdc:
        with tempfile.TemporaryDirectory(prefix="fig2pptx_mmd_") as tmp:
            mmd_in = Path(tmp) / "in.mmd"
            svg_out = Path(tmp) / "out.svg"
            mmd_in.write_text(code, encoding="utf-8")
            res = subprocess.run([mmdc, "-i", str(mmd_in), "-o", str(svg_out)], capture_output=True, text=True, timeout=30)
            if res.returncode == 0 and svg_out.exists():
                return import_svg(svg_out, slide_mode=slide_mode, font_resolver=resolver)

    raise ValueError(
        f"Unsupported Mermaid header '{header}'. Built-in offline engine supports `flowchart`/`graph` and `sequenceDiagram` "
        "(install `@mermaid-js/mermaid-cli` `mmdc` for exotic diagram types)."
    )
