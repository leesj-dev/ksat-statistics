"""평가원 도수분포 xlsx -> 추정 결과를 출력하고, 표 서식까지 갖춘 xlsx로 저장.

  python run.py data/2711_도수분포_kice.xlsx            # output/2711_등급컷.xlsx로 저장
  python run.py data/2711_도수분포_kice.xlsx --dry-run  # 저장하지 않고 결과만 보기
"""
import argparse
from pathlib import Path

import ksat_core as core
import ksat_excel
import ksat_kormath as km

HERE = Path(__file__).resolve().parent
SUBJECTS = ["생활과윤리", "윤리와사상", "한국지리", "세계지리", "동아시아사", "세계사", "정치와법", "경제", "사회·문화",
            "물리학I", "화학I", "생명과학I", "지구과학I", "물리학II", "화학II", "생명과학II", "지구과학II"]


def cut_text(first, probs):
    show = lambda c: "-" if c is None else str(c)
    if len(probs) == 1:
        return show(first)
    return show(first) + "(" + ", ".join(f"{show(c)} {core.percent(p)}" for c, p in probs.items()) + ")"


def report(name, est, rank):
    c = est.candidates[rank]
    (m0, m1), (s0, s1) = c.mean_range, c.sd_range
    n = sum(x for _, x in est.dist)
    print(f"\n[{name}] 응시 {n:,}명, 도수분포와 맞는 대응 {est.cells}개 중 후보 {len(est.candidates)}개")
    print(f"  선택한 {rank + 1}순위 (확률 {core.percent(c.prob)}): 평균 {m0:.3f}~{m1:.3f}, 표준편차 {s0:.3f}~{s1:.3f} -> 대표값 {c.point}")
    merged = [f"{t}({'·'.join(map(str, reversed(rs)))})" for t, rs in reversed(core._groups(c.mapping)) if len(rs) > 1]
    print("  표점 증발:", " ".join(merged) or "없음")
    print("  1~8등급 원점수 컷:", " / ".join(cut_text(*est.cuts()[g]) for g in range(1, 9)))
    for r, p in est.alternatives().items():
        likely = {t: q for t, q in p.items() if q >= .05}
        if len(likely) > 1:
            print(f"    원점수 {r}: " + ", ".join(f"표점 {t} {core.percent(q)}" for t, q in likely.items()))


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


def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("xlsx", type=Path)
    p.add_argument("--pick", nargs="*", default=[], metavar="과목=순위", help="1순위가 아닌 후보를 쓸 때. 예: 화학I=2")
    p.add_argument("--formula", type=Path, help="국어·수학 산출식 CSV (선택과목,a,b,c)")
    p.add_argument("--samples", type=Path, help="국어·수학 성적표 표본 CSV (선택과목,공통,선택,표준점수)")
    p.add_argument("-o", "--output", type=Path, help="저장할 xlsx (기본: output/<시험>_등급컷.xlsx)")
    p.add_argument("--dry-run", action="store_true", help="저장하지 않고 결과만 출력")
    p.add_argument("--system", choices=("2022", "2028"), default="2022",
                   help="2028: 선택과목이 없어진 2028학년도 이후 체제 (결과 출력만 지원)")
    p.add_argument("--decimals", type=int, default=0, choices=(0, 2), help="백분위 자릿수: 평가원 0, 교육청 2")
    args = p.parse_args()

    dist = core.load_distributions(args.xlsx)
    if args.system == "2028":
        if args.output:
            p.error("2028 체제는 아직 엑셀 저장을 지원하지 않습니다.")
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
        ests[name] = core.estimate(dist[name], core.tamgu_scale(args.xlsx, name))
        if not 0 <= picks.get(name, 0) < len(ests[name].candidates):
            p.error(f"{name}의 후보는 {len(ests[name].candidates)}순위까지 있습니다.")
        report(name, ests[name], picks.get(name, 0))
    formulas, notes = kormath(args, dist)
    if not formulas:
        print("\n국어·수학: 원점수 컷은 산출식(--formula)이나 성적표 표본(--samples)이 있어야 구할 수 있습니다.")
    if not args.dry_run:
        path = args.output or HERE / "output" / f"{args.xlsx.stem.split('_')[0]}_등급컷.xlsx"
        ksat_excel.save(path, dist, SUBJECTS, ests, picks, formulas, notes, args.decimals)
        print(f"\n저장: {path}")


if __name__ == "__main__":
    main()
