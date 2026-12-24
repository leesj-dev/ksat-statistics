"""평가원 도수분포 xlsx -> 추정 결과 출력, 필요하면 KSAT Statistics.xlsm의 Input에 입력.

  python run.py data/2711_도수분포_kice.xlsx            # 결과만 보기
  python run.py data/2711_도수분포_kice.xlsx --write    # 엑셀에 입력 (Output 시트를 누르면 VBA가 그림)
"""
import argparse
from pathlib import Path

import ksat_core as core
import ksat_kormath as km

HERE = Path(__file__).resolve().parent
WORKBOOK = HERE / "KSAT Statistics.xlsm"
# Input 시트 B10:B26 순서
SUBJECTS = ["생활과윤리", "윤리와사상", "한국지리", "세계지리", "동아시아사", "세계사", "정치와법", "경제", "사회·문화",
            "물리학I", "화학I", "생명과학I", "지구과학I", "물리학II", "화학II", "생명과학II", "지구과학II"]
MARK = "KSAT_EST_V2"


def cut_text(first, probs):
    show = lambda c: "-" if c is None else str(c)
    if len(probs) == 1:
        return show(first)
    return show(first) + "(" + ", ".join(f"{show(c)} {p:.0%}" for c, p in probs.items() if p >= .01) + ")"


def span(cuts):
    """컷 후보를 '43~44'처럼. 1% 미만은 뺀다. 하나뿐이면 빈칸."""
    keep = [c for c, p in cuts.items() if p >= .01]
    nums = sorted(c for c in keep if c is not None)
    if len(keep) < 2:
        return ""
    return (f"{nums[0]}~{nums[-1]}" if len(nums) > 1 else str(nums[0])) + ("/-" if None in keep else "")


def report(name, est, rank):
    c = est.candidates[rank]
    (m0, m1), (s0, s1) = c.mean_range, c.sd_range
    n = sum(x for _, x in est.dist)
    print(f"\n[{name}] 응시 {n:,}명, 도수분포와 맞는 대응 {est.cells}개 중 후보 {len(est.candidates)}개")
    print(f"  선택한 {rank + 1}순위 (확률 {c.prob:.0%}): 평균 {m0:.3f}~{m1:.3f}, 표준편차 {s0:.3f}~{s1:.3f} -> 대표값 {c.point}")
    merged = [f"{t}({'·'.join(map(str, reversed(rs)))})" for t, rs in reversed(core._groups(c.mapping)) if len(rs) > 1]
    print("  표점 증발:", " ".join(merged) or "없음")
    print("  1~8등급 원점수 컷:", " / ".join(cut_text(*est.cuts()[g]) for g in range(1, 9)))
    for r, p in est.alternatives().items():
        likely = {t: q for t, q in p.items() if q >= .05}
        if len(likely) > 1:
            print(f"    원점수 {r}: " + ", ".join(f"표점 {t} {q:.0%}" for t, q in likely.items()))


def kormath(args, dist):
    formulas, notes = [], {}
    if args.formula:
        formulas = km.load_formulas(args.formula)
    elif args.samples:
        for area, items in km.by_area(km.load_samples(args.samples)).items():
            f = km.fit(items)
            formulas += f.formulas.values()
            for s in f.rejected:
                print(f"  표본 제외(다른 표본과 모순): {s}")
            cuts = km.standard_cuts(dist[area], core.grade_table(dist[area]))
            for name in f.formulas:
                cells = [v for row in f.grid_ranges(name, cuts).values() for v in row.values()]
                notes[name] = f"표본 {sum(s[0] == name for s in items)}건, 한 값으로 정해진 칸 {sum(len(v) == 1 for v in cells)}/{len(cells)}"
    for f in formulas:
        cuts = km.standard_cuts(dist[f.area], core.grade_table(dist[f.area]))
        grid = f.grid(cuts)
        print(f"\n[{f.elective}] {f.a:.4f}*공통 + {f.b:.4f}*선택 + {f.c:.3f}   {notes.get(f.elective, '')}")
        for y in [y for y in grid if y % 4 == 0 or y == max(grid)]:
            print(f"  선택 {y:2}점: " + " / ".join("-" if v is None else str(v) for v in grid[y].values()))
    return formulas, notes


def write(path, dist, picks, ests, formulas, notes, decimals):
    import xlwings as xw

    book = xw.Book(str(path))
    app = book.app
    before = app.calculation
    app.calculation, app.screen_updating = "manual", False   # 셀을 쓸 때마다 재계산하면 매우 느리다
    try:
        fill(book, dist, picks, ests, formulas, notes, decimals)
    finally:
        app.calculation, app.screen_updating = before, True
    book.save()
    print(f"\n{path.name}의 Input 시트에 입력했습니다. Output 시트를 누르면 VBA가 표를 그립니다.")


def fill(book, dist, picks, ests, formulas, notes, decimals):
    ws, info = book.sheets["Input"], book.sheets["Intermediate"]
    ws.range("B39").value = decimals

    def column(cell, values, rows):
        ws.range(cell).resize(rows, 1).value = [[v] for v in values] + [[None]] * (rows - len(values))

    for area, t, n in (("국어", "O4", "R4"), ("수학", "W4", "Z4")):
        d = dist.get(area, [])
        column(t, [x for x, _ in d], 147)
        column(n, [x for _, x in d], 147)
    blocks = {}
    for m in range(1, 4):
        titles = ws.range((55 * m - 54, 31)).resize(1, 67).value
        for n in range(1, 8):
            title = titles[11 * (n - 1)]
            if title:
                blocks[core.normalize(title)] = 55 * m - 51, 11 * n + 23
    names = ws.range("B10").resize(len(SUBJECTS), 1).value
    points = []
    table = [[MARK] + [None] * 62]
    for i, name in enumerate(SUBJECTS):
        if core.normalize(names[i]) != name:
            raise ValueError(f"Input!B{10 + i}의 과목이 {name}이 아닙니다.")
        d = dist.get(name, [])
        row, col = blocks[name]
        column((row, col), [t for t, _ in d], 49)
        column((row, col + 3), [c for _, c in d], 49)
        if name not in ests:
            points.append([None, None])
            table.append([name] + [None] * 62)
            continue
        est, c = ests[name], ests[name].candidates[picks.get(name, 0)]
        points.append(list(c.point))
        (m0, m1), (s0, s1) = c.mean_range, c.sd_range
        text = f"{picks.get(name, 0) + 1}순위 확률 {c.prob:.0%} | 평균 {m0:.2f}~{m1:.2f} | 표준편차 {s0:.2f}~{s1:.2f}"
        alt = est.alternatives()
        notes_by_raw = []
        for r in range(51):
            other = [f"{t}({p:.0%})" for t, p in alt.get(r, {}).items() if t is not None and t != c.mapping.get(r) and p >= .05]
            notes_by_raw.append("? " + " ".join(other) if other else None)
        cuts = est.cuts()
        # 1 과목, 2~3 (평균, 표준편차), 4 설명, 5~12 컷 범위(문자열), 13~63 원점수 0~50의 다른 가능성
        table.append([name, *c.point, text, *[span(cuts[g][1]) or None for g in range(1, 9)], *notes_by_raw])
    ws.range("C10").value = points
    info.clear()
    info.range("A1").value = table
    if formulas:
        info.range("A21").value = [[f.elective, float(f.a), float(f.b), float(f.c), *km.FULL[f.area], notes.get(f.elective)] for f in formulas]
    book.sheets["Input"].activate()


def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("xlsx", type=Path)
    p.add_argument("--pick", nargs="*", default=[], metavar="과목=순위", help="1순위가 아닌 후보를 쓸 때. 예: 화학I=2")
    p.add_argument("--formula", type=Path, help="국어·수학 산출식 CSV (선택과목,a,b,c)")
    p.add_argument("--samples", type=Path, help="국어·수학 성적표 표본 CSV (선택과목,공통,선택,표준점수)")
    p.add_argument("--write", nargs="?", type=Path, const=WORKBOOK, help="엑셀에 입력")
    p.add_argument("--system", choices=("2022", "2028"), default="2022",
                   help="2028: 선택과목이 없어진 2028학년도 이후 체제 (결과 출력만 지원)")
    p.add_argument("--decimals", type=int, default=0, choices=(0, 2), help="백분위 자릿수: 평가원 0, 교육청 2")
    args = p.parse_args()

    dist = core.load_distributions(args.xlsx)
    if args.system == "2028":
        if args.write:
            p.error("2028 체제는 아직 엑셀 그리기를 지원하지 않습니다.")
        for name, d in dist.items():
            sc = core.KORMATH_2028 if name in ("국어", "수학") else core.TAMGU_2028 if name in ("통합사회", "통합과학") else None
            if not sc:
                continue
            try:
                report(name, core.estimate(d, sc), 0)
            except ValueError as error:
                print(f"\n[{name}] {error}")
        return
    picks = {core.normalize(k): int(v) - 1 for k, v in (x.split("=") for x in args.pick)}
    unknown = set(picks) - set(SUBJECTS)
    if unknown:
        p.error(f"모르는 과목: {', '.join(unknown)}")
    ests = {}
    for name in SUBJECTS:
        if name not in dist:
            print(f"\n[{name}] 파일에 없음")
            continue
        ests[name] = core.estimate(dist[name])
        report(name, ests[name], picks.get(name, 0))
    formulas, notes = kormath(args, dist)
    if not formulas:
        print("\n국어·수학: 원점수 컷은 산출식(--formula)이나 성적표 표본(--samples)이 있어야 구할 수 있습니다.")
    if args.write:
        write(args.write.resolve(), dist, picks, ests, formulas, notes, args.decimals)


if __name__ == "__main__":
    main()
