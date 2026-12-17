"""SVG 2D affine transforms and full SVG path parser -> cubic Bezier commands."""

from __future__ import annotations

import math
import re
from dataclasses import dataclass
from typing import Any


@dataclass(frozen=True)
class Affine2D:
    """2D affine matrix:
    x' = a*x + c*y + e
    y' = b*x + d*y + f
    """

    a: float = 1.0
    b: float = 0.0
    c: float = 0.0
    d: float = 1.0
    e: float = 0.0
    f: float = 0.0

    def apply(self, x: float, y: float) -> tuple[float, float]:
        return (self.a * x + self.c * y + self.e, self.b * x + self.d * y + self.f)

    def compose(self, other: "Affine2D") -> "Affine2D":
        """Return self * other (apply other first, then self)."""
        return Affine2D(
            a=self.a * other.a + self.c * other.b,
            b=self.b * other.a + self.d * other.b,
            c=self.a * other.c + self.c * other.d,
            d=self.b * other.c + self.d * other.d,
            e=self.a * other.e + self.c * other.f + self.e,
            f=self.b * other.e + self.d * other.f + self.f,
        )

    @property
    def avg_scale(self) -> float:
        sx = math.hypot(self.a, self.b)
        sy = math.hypot(self.c, self.d)
        return 0.5 * (sx + sy)


_TRANSFORM_RE = re.compile(r"([a-zA-Z]+)\s*\(([^)]*)\)")
_NUM_RE = re.compile(r"[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?")


def parse_transform(transform_str: str | None) -> Affine2D:
    if not transform_str:
        return Affine2D()
    mat = Affine2D()
    for match in _TRANSFORM_RE.finditer(transform_str):
        kind = match.group(1).strip().lower()
        nums = [float(n) for n in _NUM_RE.findall(match.group(2))]
        if kind == "translate" and len(nums) >= 1:
            tx = nums[0]
            ty = nums[1] if len(nums) >= 2 else 0.0
            mat = mat.compose(Affine2D(1, 0, 0, 1, tx, ty))
        elif kind == "scale" and len(nums) >= 1:
            sx = nums[0]
            sy = nums[1] if len(nums) >= 2 else sx
            mat = mat.compose(Affine2D(sx, 0, 0, sy, 0, 0))
        elif kind == "rotate" and len(nums) >= 1:
            rad = math.radians(nums[0])
            cos_a, sin_a = math.cos(rad), math.sin(rad)
            rot = Affine2D(cos_a, sin_a, -sin_a, cos_a, 0, 0)
            if len(nums) >= 3:
                cx, cy = nums[1], nums[2]
                rot = (
                    Affine2D(1, 0, 0, 1, cx, cy)
                    .compose(rot)
                    .compose(Affine2D(1, 0, 0, 1, -cx, -cy))
                )
            mat = mat.compose(rot)
        elif kind == "matrix" and len(nums) >= 6:
            mat = mat.compose(Affine2D(*nums[:6]))
        elif kind == "skewx" and len(nums) >= 1:
            mat = mat.compose(Affine2D(1, 0, math.tan(math.radians(nums[0])), 1, 0, 0))
        elif kind == "skewy" and len(nums) >= 1:
            mat = mat.compose(Affine2D(1, math.tan(math.radians(nums[0])), 0, 1, 0, 0))
    return mat


def _arc_to_cubic_beziers(
    x1: float,
    y1: float,
    rx: float,
    ry: float,
    phi_deg: float,
    large_arc: int,
    sweep: int,
    x2: float,
    y2: float,
) -> list[tuple[float, float, float, float, float, float]]:
    """Convert SVG elliptical arc to one or more cubic Bezier segments (cx1, cy1, cx2, cy2, x, y)."""
    if abs(x1 - x2) < 1e-9 and abs(y1 - y2) < 1e-9:
        return []
    rx = abs(rx)
    ry = abs(ry)
    if rx < 1e-9 or ry < 1e-9:
        return [(x1, y1, x2, y2, x2, y2)]

    phi = math.radians(phi_deg % 360.0)
    cos_p, sin_p = math.cos(phi), math.sin(phi)

    dx2 = (x1 - x2) * 0.5
    dy2 = (y1 - y2) * 0.5
    x1p = cos_p * dx2 + sin_p * dy2
    y1p = -sin_p * dx2 + cos_p * dy2

    # Ensure radii are large enough
    rx_sq = rx * rx
    ry_sq = ry * ry
    x1p_sq = x1p * x1p
    y1p_sq = y1p * y1p

    lam = x1p_sq / rx_sq + y1p_sq / ry_sq
    if lam > 1.0:
        s = math.sqrt(lam)
        rx *= s
        ry *= s
        rx_sq = rx * rx
        ry_sq = ry * ry

    num = max(0.0, rx_sq * ry_sq - rx_sq * y1p_sq - ry_sq * x1p_sq)
    den = rx_sq * y1p_sq + ry_sq * x1p_sq
    coef = math.sqrt(num / den) if den > 1e-12 else 0.0
    if large_arc == sweep:
        coef = -coef

    cxp = coef * (rx * y1p / ry)
    cyp = coef * (-ry * x1p / rx)

    cx = cos_p * cxp - sin_p * cyp + (x1 + x2) * 0.5
    cy = sin_p * cxp + cos_p * cyp + (y1 + y2) * 0.5

    def vec_angle(ux: float, uy: float, vx: float, vy: float) -> float:
        dot = ux * vx + uy * vy
        mag = math.hypot(ux, uy) * math.hypot(vx, vy)
        if mag < 1e-12:
            return 0.0
        cos_v = max(-1.0, min(1.0, dot / mag))
        ang = math.acos(cos_v)
        if ux * vy - uy * vx < 0:
            ang = -ang
        return ang

    ux = (x1p - cxp) / rx
    uy = (y1p - cyp) / ry
    vx = (-x1p - cxp) / rx
    vy = (-y1p - cyp) / ry

    theta1 = vec_angle(1.0, 0.0, ux, uy)
    dtheta = vec_angle(ux, uy, vx, vy)
    if not sweep and dtheta > 0:
        dtheta -= 2.0 * math.pi
    elif sweep and dtheta < 0:
        dtheta += 2.0 * math.pi

    n_segs = max(1, int(math.ceil(abs(dtheta) / (math.pi / 2.0))))
    delta = dtheta / n_segs
    alpha = (4.0 / 3.0) * math.tan(delta / 4.0)

    segments: list[tuple[float, float, float, float, float, float]] = []
    for i in range(n_segs):
        t1 = theta1 + i * delta
        t2 = t1 + delta
        cos1, sin1 = math.cos(t1), math.sin(t1)
        cos2, sin2 = math.cos(t2), math.sin(t2)

        p1x, p1y = cos1, sin1
        p2x, p2y = cos2, sin2
        c1x, c1y = p1x - alpha * sin1, p1y + alpha * cos1
        c2x, c2y = p2x + alpha * sin2, p2y - alpha * cos2

        def to_canvas(px: float, py: float) -> tuple[float, float]:
            ex = rx * px
            ey = ry * py
            return (cos_p * ex - sin_p * ey + cx, sin_p * ex + cos_p * ey + cy)

        qc1x, qc1y = to_canvas(c1x, c1y)
        qc2x, qc2y = to_canvas(c2x, c2y)
        qx2, qy2 = to_canvas(p2x, p2y)
        segments.append((qc1x, qc1y, qc2x, qc2y, qx2, qy2))

    return segments


# Tokenize SVG path `d`: commands and numbers (handling compact arc flags!)
_CMD_SET = set("MmLlHhVvCcSsQqTtAaZz")


def _tokenize_path(d: str) -> list[str]:
    tokens: list[str] = []
    i = 0
    n = len(d)
    while i < n:
        ch = d[i]
        if ch in " \t\r\n,":
            i += 1
            continue
        if ch in _CMD_SET:
            tokens.append(ch)
            i += 1
            continue
        m = _NUM_RE.match(d, i)
        if m:
            tokens.append(m.group(0))
            i = m.end()
        else:
            i += 1
    return tokens


def _read_flag(tokens: list[str], idx: int) -> tuple[int, int]:
    """SVG arc flags (0 or 1) can be concatenated with the next flag/number like '0115'."""
    tok = tokens[idx]
    if tok in ("0", "1"):
        return int(tok), idx + 1
    if tok and tok[0] in ("0", "1"):
        flag = int(tok[0])
        tokens[idx] = tok[1:]
        return flag, idx
    return int(float(tok) != 0), idx + 1


def parse_svg_path(d: str, transform: Affine2D | None = None) -> tuple[list[list[Any]], bool]:
    """Parse an SVG `d` string into absolute DrawingML-ready commands: M, L, C, Z.

    Returns (commands, has_close).
    """
    mat = transform or Affine2D()
    tokens = _tokenize_path(d)
    commands: list[list[Any]] = []
    has_close = False

    idx = 0
    n = len(tokens)
    cmd = ""
    cx, cy = 0.0, 0.0
    sx, sy = 0.0, 0.0
    last_ctrl_x, last_ctrl_y = 0.0, 0.0
    last_cmd = ""

    def next_float() -> float:
        nonlocal idx
        v = float(tokens[idx])
        idx += 1
        return v

    def has_more_numbers() -> bool:
        return idx < n and tokens[idx] not in _CMD_SET

    def ensure_moved() -> None:
        """DrawingML <a:path> requires <a:moveTo> after <a:close/> before drawing again."""
        if commands and commands[-1][0] == "Z":
            tx0, ty0 = mat.apply(cx, cy)
            commands.append(["M", tx0, ty0])

    while idx < n:
        if tokens[idx] in _CMD_SET:
            cmd = tokens[idx]
            idx += 1
        elif not cmd:
            break

        if cmd in ("M", "m"):
            first = True
            while has_more_numbers():
                x, y = next_float(), next_float()
                if cmd == "m":
                    x += cx
                    y += cy
                tx, ty = mat.apply(x, y)
                if first:
                    commands.append(["M", tx, ty])
                    sx, sy = x, y
                    first = False
                else:
                    commands.append(["L", tx, ty])
                cx, cy = x, y
                last_ctrl_x, last_ctrl_y = cx, cy
                last_cmd = cmd
            # Subsequent implicit coords behave like L/l
            cmd = "L" if cmd == "M" else "l"

        elif cmd in ("L", "l"):
            while has_more_numbers():
                ensure_moved()
                x, y = next_float(), next_float()
                if cmd == "l":
                    x += cx
                    y += cy
                tx, ty = mat.apply(x, y)
                commands.append(["L", tx, ty])
                cx, cy = x, y
                last_ctrl_x, last_ctrl_y = cx, cy
                last_cmd = cmd

        elif cmd in ("H", "h"):
            while has_more_numbers():
                ensure_moved()
                x = next_float()
                if cmd == "h":
                    x += cx
                tx, ty = mat.apply(x, cy)
                commands.append(["L", tx, ty])
                cx = x
                last_ctrl_x, last_ctrl_y = cx, cy
                last_cmd = cmd

        elif cmd in ("V", "v"):
            while has_more_numbers():
                ensure_moved()
                y = next_float()
                if cmd == "v":
                    y += cy
                tx, ty = mat.apply(cx, y)
                commands.append(["L", tx, ty])
                cy = y
                last_ctrl_x, last_ctrl_y = cx, cy
                last_cmd = cmd

        elif cmd in ("C", "c"):
            while has_more_numbers():
                ensure_moved()
                x1, y1 = next_float(), next_float()
                x2, y2 = next_float(), next_float()
                x, y = next_float(), next_float()
                if cmd == "c":
                    x1 += cx
                    y1 += cy
                    x2 += cx
                    y2 += cy
                    x += cx
                    y += cy
                t1x, t1y = mat.apply(x1, y1)
                t2x, t2y = mat.apply(x2, y2)
                tx, ty = mat.apply(x, y)
                commands.append(["C", t1x, t1y, t2x, t2y, tx, ty])
                last_ctrl_x, last_ctrl_y = x2, y2
                cx, cy = x, y
                last_cmd = cmd

        elif cmd in ("S", "s"):
            while has_more_numbers():
                ensure_moved()
                if last_cmd in ("C", "c", "S", "s"):
                    x1 = 2 * cx - last_ctrl_x
                    y1 = 2 * cy - last_ctrl_y
                else:
                    x1, y1 = cx, cy
                x2, y2 = next_float(), next_float()
                x, y = next_float(), next_float()
                if cmd == "s":
                    x2 += cx
                    y2 += cy
                    x += cx
                    y += cy
                t1x, t1y = mat.apply(x1, y1)
                t2x, t2y = mat.apply(x2, y2)
                tx, ty = mat.apply(x, y)
                commands.append(["C", t1x, t1y, t2x, t2y, tx, ty])
                last_ctrl_x, last_ctrl_y = x2, y2
                cx, cy = x, y
                last_cmd = cmd

        elif cmd in ("Q", "q"):
            while has_more_numbers():
                ensure_moved()
                qx, qy = next_float(), next_float()
                x, y = next_float(), next_float()
                if cmd == "q":
                    qx += cx
                    qy += cy
                    x += cx
                    y += cy
                c1x = cx + (2.0 / 3.0) * (qx - cx)
                c1y = cy + (2.0 / 3.0) * (qy - cy)
                c2x = x + (2.0 / 3.0) * (qx - x)
                c2y = y + (2.0 / 3.0) * (qy - y)
                t1x, t1y = mat.apply(c1x, c1y)
                t2x, t2y = mat.apply(c2x, c2y)
                tx, ty = mat.apply(x, y)
                commands.append(["C", t1x, t1y, t2x, t2y, tx, ty])
                last_ctrl_x, last_ctrl_y = qx, qy
                cx, cy = x, y
                last_cmd = cmd

        elif cmd in ("T", "t"):
            while has_more_numbers():
                ensure_moved()
                if last_cmd in ("Q", "q", "T", "t"):
                    qx = 2 * cx - last_ctrl_x
                    qy = 2 * cy - last_ctrl_y
                else:
                    qx, qy = cx, cy
                x, y = next_float(), next_float()
                if cmd == "t":
                    x += cx
                    y += cy
                c1x = cx + (2.0 / 3.0) * (qx - cx)
                c1y = cy + (2.0 / 3.0) * (qy - cy)
                c2x = x + (2.0 / 3.0) * (qx - x)
                c2y = y + (2.0 / 3.0) * (qy - y)
                t1x, t1y = mat.apply(c1x, c1y)
                t2x, t2y = mat.apply(c2x, c2y)
                tx, ty = mat.apply(x, y)
                commands.append(["C", t1x, t1y, t2x, t2y, tx, ty])
                last_ctrl_x, last_ctrl_y = qx, qy
                cx, cy = x, y
                last_cmd = cmd

        elif cmd in ("A", "a"):
            while has_more_numbers():
                ensure_moved()
                rx = next_float()
                ry = next_float()
                rot = next_float()
                large_arc, idx = _read_flag(tokens, idx)
                sweep, idx = _read_flag(tokens, idx)
                x = next_float()
                y = next_float()
                if cmd == "a":
                    x += cx
                    y += cy
                for c1x, c1y, c2x, c2y, ex, ey in _arc_to_cubic_beziers(
                    cx, cy, rx, ry, rot, large_arc, sweep, x, y
                ):
                    t1x, t1y = mat.apply(c1x, c1y)
                    t2x, t2y = mat.apply(c2x, c2y)
                    tx, ty = mat.apply(ex, ey)
                    commands.append(["C", t1x, t1y, t2x, t2y, tx, ty])
                cx, cy = x, y
                last_ctrl_x, last_ctrl_y = cx, cy
                last_cmd = cmd

        elif cmd in ("Z", "z"):
            commands.append(["Z"])
            has_close = True
            cx, cy = sx, sy
            last_ctrl_x, last_ctrl_y = cx, cy
            last_cmd = cmd
            cmd = ""

    return commands, has_close


def path_bbox(commands: list[list[Any]]) -> tuple[float, float, float, float]:
    """Compute bounding box (x, y, w, h) from parsed M/L/C/Z commands."""
    xs: list[float] = []
    ys: list[float] = []
    for c in commands:
        op = c[0]
        if op in ("M", "L"):
            xs.append(c[1])
            ys.append(c[2])
        elif op == "C":
            xs.extend([c[1], c[3], c[5]])
            ys.extend([c[2], c[4], c[6]])
    if not xs:
        return (0.0, 0.0, 0.0, 0.0)
    min_x, max_x = min(xs), max(xs)
    min_y, max_y = min(ys), max(ys)
    return (min_x, min_y, max_x - min_x, max_y - min_y)


def rect_to_commands(
    x: float, y: float, w: float, h: float, rx: float = 0.0, transform: Affine2D | None = None
) -> list[list[Any]]:
    """Convert an SVG <rect> (optionally rounded) into M/L/C/Z commands."""
    mat = transform or Affine2D()
    r = min(max(0.0, rx), w / 2.0, h / 2.0)
    if r < 1e-6:
        pts = [mat.apply(x, y), mat.apply(x + w, y), mat.apply(x + w, y + h), mat.apply(x, y + h)]
        return [["M", *pts[0]], ["L", *pts[1]], ["L", *pts[2]], ["L", *pts[3]], ["Z"]]
    k = 0.5522847498 * r
    d = (
        f"M {x + r} {y} "
        f"L {x + w - r} {y} "
        f"C {x + w - r + k} {y} {x + w} {y + r - k} {x + w} {y + r} "
        f"L {x + w} {y + h - r} "
        f"C {x + w} {y + h - r + k} {x + w - r + k} {y + h} {x + w - r} {y + h} "
        f"L {x + r} {y + h} "
        f"C {x + r - k} {y + h} {x} {y + h - r + k} {x} {y + h - r} "
        f"L {x} {y + r} "
        f"C {x} {y + r - k} {x + r - k} {y} {x + r} {y} Z"
    )
    cmds, _ = parse_svg_path(d, transform=mat)
    return cmds


def ellipse_to_commands(
    cx: float, cy: float, rx: float, ry: float, transform: Affine2D | None = None
) -> list[list[Any]]:
    """Convert an SVG <ellipse>/<circle> into 4 cubic Bezier segments."""
    mat = transform or Affine2D()
    kx = 0.5522847498 * rx
    ky = 0.5522847498 * ry
    d = (
        f"M {cx} {cy - ry} "
        f"C {cx + kx} {cy - ry} {cx + rx} {cy - ky} {cx + rx} {cy} "
        f"C {cx + rx} {cy + ky} {cx + kx} {cy + ry} {cx} {cy + ry} "
        f"C {cx - kx} {cy + ry} {cx - rx} {cy + ky} {cx - rx} {cy} "
        f"C {cx - rx} {cy - ky} {cx - kx} {cy - ry} {cx} {cy - ry} Z"
    )
    cmds, _ = parse_svg_path(d, transform=mat)
    return cmds
