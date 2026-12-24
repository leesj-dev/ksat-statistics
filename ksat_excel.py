"""추정 결과를 표 서식까지 갖춘 xlsx로 저장한다. Excel이나 매크로가 필요 없다."""
import math

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

import ksat_core as core
import ksat_kormath as km

FACE = "KoPubWorldDotum Light"
CENTER = Alignment(horizontal="center", vertical="center")
THIN = Side(style="thin")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
fill = lambda rgb: PatternFill("solid", fgColor=rgb)
HEAD, TITLE, NAME = fill("FFFB85"), fill("BDD7EE"), fill("DDEBF7")
CUT, NO_SCORE, BLANK_GRADE = fill("FFCC00"), fill("000000"), fill("FF99CC")   # 등급컷, 나올 수 없는 점수, 받은 사람이 없는 등급
RED = "FF0000"
COUNT, RATE = "#,##0", "0.00%"

# 도수분포 표가 놓이는 자리(세로 3줄). 컷 상자는 일반선택 3열, 과학 2열로 놓는다.
TABLES = [["생활과윤리", "윤리와사상", "한국지리", "물리학I", "화학I", "생명과학I", "지구과학I"],
          ["세계지리", "동아시아사", "세계사", "물리학II", "화학II", "생명과학II", "지구과학II"],
          ["정치와법", "경제", "사회·문화"]]
LABEL = {"생활과윤리": "생활과 윤리", "윤리와사상": "윤리와 사상", "정치와법": "정치와 법"}
ABSOLUTE = {"영어": (6, [90, 80, 70, 60, 50, 40, 30, 20, 0]), "한국사": (9, [40, 35, 30, 25, 20, 15, 10, 5, 0])}


def label(name):
    return LABEL.get(name, name)


def span(cuts):
    """컷 후보를 '43~44'처럼. 1% 미만은 뺀다. 하나뿐이면 빈칸."""
    keep = [c for c, p in cuts.items() if p >= .01]
    nums = sorted(c for c in keep if c is not None)
    if len(keep) < 2:
        return ""
    return (f"{nums[0]}~{nums[-1]}" if len(nums) > 1 else str(nums[0])) + ("/-" if None in keep else "")


def put(ws, row, col, value, paint=None, fmt=None, bold=False):
    cell = ws.cell(row, col, value)
    cell.font, cell.alignment, cell.border = Font(name=FACE, size=11, bold=bold), CENTER, BOX
    if paint:
        cell.fill = paint
    if fmt:
        cell.number_format = fmt
    return cell


def small(ws, row, col, value, color=None, center=False):
    cell = ws.cell(row, col, value)
    cell.font = Font(name=FACE, size=8, color=color)
    if center:
        cell.alignment = CENTER


def title(ws, row, col, width, value, paint=None):
    for c in range(col, col + width):
        put(ws, row, c, None, paint, bold=True)
    ws.cell(row, col).value = value
    ws.merge_cells(start_row=row, end_row=row, start_column=col, end_column=col + width - 1)


def percentile(above, count, total, decimals):
    unit = 10 ** decimals
    value = math.floor(100 * unit * (1 - (above + count / 2) / total) + .5 + 1e-9) / unit
    return value if decimals else int(value)


def cut_box(ws, row, col, name, unit, cuts, spans=()):
    """cuts: 1~9등급 컷. None은 등급 블랭크."""
    title(ws, row, col, 2, name)
    put(ws, row + 1, col, unit)
    put(ws, row + 1, col + 1, "등급")
    for g, cut in enumerate(cuts, 1):
        put(ws, row + 1 + g, col, "-" if cut is None else cut, BLANK_GRADE if cut is None else None)
        put(ws, row + 1 + g, col + 1, g)
    for g, text in enumerate(spans, 1):
        if text:
            small(ws, row + 1 + g, col + 2, text, RED, center=True)


def standard_table(ws, col, name, dist, decimals):
    """국어·수학 표준점수 도수분포. 1~9등급 표준점수 컷을 돌려준다."""
    total, grades, above = sum(c for _, c in dist), core.grade_table(dist), 0
    title(ws, 1, col, 5, name, TITLE)
    put(ws, 1, col + 5, "응시 인원", HEAD)
    put(ws, 1, col + 6, total, fmt=COUNT)
    for i, text in enumerate(("표준점수", "등급", "백분위", "인원수", "비율", "누적 인원", "누적 비율")):
        put(ws, 3, col + i, text, HEAD)
    cuts = {grades[t][0]: t for t, _ in dist}
    for row, (t, n) in enumerate(dist, 4):
        values = t, grades[t][0], percentile(above, n, total, decimals), n, n / total, above + n, (above + n) / total
        above += n
        for i, (v, fmt) in enumerate(zip(values, (None, None, None, COUNT, RATE, COUNT, RATE))):
            put(ws, row, col + i, v, CUT if cuts[grades[t][0]] == t else None, fmt)
    return [cuts.get(g) for g in range(1, 10)]


def full_mapping(candidate):
    """아무도 받지 않아 대응에 빠진 맨 아래 점수까지 채운 {원점수: 표준점수}."""
    (mean, sd), sc = candidate.point, candidate.sc
    return {r: candidate.mapping.get(r, math.floor(sc.scale * (r - mean) / sd + sc.center + .5 + 1e-9)) for r in sc.raws}


def subject_table(ws, top, col, name, est, rank, decimals):
    """탐구 원점수-표준점수 표. 1~9등급 원점수 컷을 돌려준다."""
    c, counts, total = est.candidates[rank], dict(est.dist), sum(n for _, n in est.dist)
    mapping = full_mapping(c)
    (m0, m1), (s0, s1) = c.mean_range, c.sd_range
    title(ws, top, col, 2, label(name), TITLE)
    for i, (text, value, fmt) in enumerate((("평균", c.point[0], "0.00##"), ("표준편차", c.point[1], "0.00##"), ("응시 인원", total, COUNT))):
        put(ws, top, col + 2 + 2 * i, text, HEAD)
        put(ws, top, col + 3 + 2 * i, value, fmt=fmt)
    small(ws, top + 1, col, f"{rank + 1}순위 확률 {core.percent(c.prob)} | 평균 {m0:.2f}~{m1:.2f} | 표준편차 {s0:.2f}~{s1:.2f}")
    for i, text in enumerate(("원점수", "표준점수", "등급", "백분위", "인원수", "비율", "누적 인원", "누적 비율")):
        put(ws, top + 2, col + i, text, HEAD)

    at = lambda raw: top + 53 - raw      # 50점이 첫 줄
    for raw in range(51):
        put(ws, at(raw), col, raw)
        for i in range(1, 8):
            put(ws, at(raw), col + i, None, None if raw in mapping else NO_SCORE)
    cuts, above = {}, 0
    for t in sorted(set(mapping.values()), reverse=True):
        raws = [r for r in mapping if mapping[r] == t]
        first, last, n = at(max(raws)), at(min(raws)), counts.get(t, 0)
        grade = est.grades[t][0] if n else 1 + sum(above >= lim * total for lim in core.GRADE_LIMITS)
        values = t, grade, percentile(above, n, total, decimals), n, n / total, above + n, (above + n) / total
        above += n
        for i, (v, fmt) in enumerate(zip(values, (None, None, None, COUNT, RATE, COUNT, RATE)), 1):
            ws.cell(first, col + i).value = v
            for row in range(first, last + 1):
                if fmt:
                    ws.cell(row, col + i).number_format = fmt
                if not n:
                    ws.cell(row, col + i).fill = NO_SCORE
            if last > first:
                ws.merge_cells(start_row=first, end_row=last, start_column=col + i, end_column=col + i)
        if n:
            cuts[grade] = min(raws), first, last
    for raw, first, last in cuts.values():
        ws.cell(at(raw), col).fill = CUT
        for row in range(first, last + 1):
            for i in range(1, 8):
                ws.cell(row, col + i).fill = CUT
    for raw, options in est.alternatives().items():
        other = [f"{t}({core.percent(p)})" for t, p in options.items() if t is not None and t != c.mapping.get(raw)]
        if other:
            small(ws, at(raw), col + 8, "? " + " ".join(other), RED)
    return [cuts[g][0] if g in cuts else None for g in range(1, 10)]


def summary(ws, subjects, ests, picks):
    title(ws, 1, 1, 4, "과목별 평균 및 표준편차")
    for i, text in enumerate(("영역", "과목", "평균", "표준편차"), 1):
        put(ws, 3, i, text, HEAD)
    for row, name in enumerate(subjects, 4):
        put(ws, row, 1, "사회탐구" if row == 4 else "과학탐구" if row == 13 else None)
        put(ws, row, 2, label(name), NAME)
        point = ests[name].candidates[picks.get(name, 0)].point if name in ests else (None, None)
        for i, v in enumerate(point):
            put(ws, row, 3 + i, v, fmt="0.00##")
    ws.merge_cells("A4:A12")
    ws.merge_cells("A13:A20")


def kormath_sheet(book, dist, formulas, notes):
    ws = book.create_sheet("국수 등급컷")
    ws.column_dimensions["A"].width = 12
    for c in range(2, 27):
        ws.column_dimensions[get_column_letter(c)].width = 5.5
    top = 1
    for f in formulas:
        grid = f.grid(km.standard_cuts(dist[f.area], core.grade_table(dist[f.area])))
        note = notes.get(f.elective)
        ws.cell(top, 1, f.elective).font = Font(name=FACE, size=11, bold=True)
        ws.cell(top, 2, f"표준점수 = {f.a:.4f}×공통 + {f.b:.4f}×선택 + {f.c:.3f}" + (f"   ({note})" if note else "")).font = Font(name=FACE, size=11)
        put(ws, top + 1, 1, "등급＼선택", HEAD)
        for g in range(1, 9):
            put(ws, top + 1 + g, 1, g)
        for c, (y, row) in enumerate(grid.items(), 2):
            put(ws, top + 1, c, y, HEAD)
            for g, v in row.items():
                put(ws, top + 1 + g, c, "-" if v is None else v)
        top += 11


def save(path, dist, subjects, ests, picks, formulas=(), notes=None, decimals=0):
    book = Workbook()
    ws = book.active
    ws.title = "등급컷"
    ws.sheet_view.zoomScale = 63
    ws.sheet_format.defaultRowHeight, ws.sheet_format.customHeight = 16, True
    summary(ws, subjects, ests, picks)
    title(ws, 1, 6, 8, "등급컷")
    for name, box, col in (("국어", 6, 15), ("수학", 9, 23)):
        if dist.get(name):
            cut_box(ws, 3, box, name, "표준점수", standard_table(ws, col, name, dist[name], decimals))
    for name, (col, cuts) in ABSOLUTE.items():
        cut_box(ws, 15, col, name, "원점수", cuts)
    for m, names in enumerate(TABLES):
        for n, name in enumerate(names):
            if name not in ests:
                continue
            est = ests[name]
            cuts = subject_table(ws, 55 * m + 1, 9 * n + 31, name, est, picks.get(name, 0), decimals)
            row, col = (12 * m + 27, 3 * n + 6) if n < 3 else (12 * n + 27, 3 * m + 6)
            cut_box(ws, row, col, label(name), "원점수", cuts, [span(p) for _, p in est.cuts().values()])
    for c in range(1, 31 + 9 * 7):
        ws.column_dimensions[get_column_letter(c)].width = 7 if c in (8, 11) else 8 if 6 <= c <= 13 else 10
    if formulas:
        kormath_sheet(book, dist, formulas, notes or {})
    path.parent.mkdir(parents=True, exist_ok=True)
    book.save(path)
