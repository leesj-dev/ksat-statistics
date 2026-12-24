"""data/의 모든 도수분포를 추정하고, 기준값 CSV가 있으면 맞춰 본다.

  python validate.py                  # 추정이 되는지와 후보 수
  python validate.py --ref ref.csv    # 기준값과 비교

기준값 CSV 열: 시험,과목,평균,표준편차,증발
  증발은 평균·표준편차가 표와 어긋날 때만 쓴다. 겹친 원점수 쌍의 큰 쪽을 공백으로 나열하고,
  겹친 곳이 없으면 0. 남의 표를 옮긴 자료이므로 기준값 자체는 리포에 두지 않는다.
"""
import argparse
import csv
import math
from collections import Counter
from multiprocessing import Pool
from pathlib import Path

import ksat_core as core
from run import SUBJECTS


def work(job):
    exam, name, dist = job
    return (exam, name), core.estimate(dist, core.tamgu_scale(exam, name))


def reference(row, dist):
    raws = [r for r in reversed(core.tamgu_scale(row["시험"], row["과목"]).raws)]
    if not row["증발"]:
        m, s = float(row["평균"]), float(row["표준편차"])
        return {r: math.floor(10 * (r - m) / s + 50.5 + 1e-9) for r in raws}
    merged, scores, out = set(map(int, row["증발"].split())), iter(t for t, _ in dist), {}
    for r in raws:
        out[r] = out[r + 1] if r + 1 in merged and r + 1 in out else next(scores)
    return out


def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("--ref", type=Path)
    args = p.parse_args()
    jobs = []
    for f in sorted((Path(__file__).parent / "data").glob("*.xlsx")):
        dist = core.load_distributions(f)
        jobs += [(f.name[:4], s, dist[s]) for s in SUBJECTS]
    with Pool() as pool:
        results = dict(pool.map(work, jobs))
    ref = {}
    if args.ref:
        with open(args.ref, encoding="utf-8-sig", newline="") as f:
            ref = {(r["시험"], r["과목"]): r for r in csv.DictReader(f)}

    total = Counter()
    for exam in sorted({e for e, _ in results}):
        c = Counter()
        for (e, name), est in results.items():
            if e != exam:
                continue
            c["과목"] += 1
            c["후보 1개"] += len(est.candidates) == 1
            c["확률 90% 이상"] += est.best.prob >= .9
            if (e, name) not in ref:
                continue
            c["비교"] += 1
            true = reference(ref[e, name], est.dist)
            hit = [i for i, q in enumerate(est.candidates) if all(true.get(r) == t for r, t in q.mapping.items())]
            c["후보에 포함"] += bool(hit)
            c["1순위 일치"] += hit[:1] == [0]
            cuts = core.raw_cuts(true, est.grades)
            for g, (first, probs) in est.cuts().items():
                c["컷"] += 1
                c["컷 일치"] += first == cuts[g]
                c["컷 범위 안"] += cuts[g] in probs
        total += c
        print(exam, " ".join(f"{k} {v}" for k, v in c.items()))
    print("합계", " ".join(f"{k} {v}" for k, v in total.items()))


if __name__ == "__main__":
    main()
