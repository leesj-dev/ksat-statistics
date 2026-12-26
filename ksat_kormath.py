"""국어·수학(공통+선택, 2022~2027학년도) 원점수 등급컷.

표준점수 = 반올림(a*공통 + b*선택 + c). a는 같은 영역의 모든 선택과목이 공유하고 b, c는
선택과목마다 다르다. 도수분포에는 공통·선택 점수가 섞여 있어 이 계수를 도수분포만으로는
구할 수 없다. 그래서 (1) 공개된 산출식을 넣거나 (2) 성적표 표본으로 추정한다.
"""
import csv
import math
import random
from collections import defaultdict
from dataclasses import dataclass

ELECTIVES = {"화법과작문": "국어", "언어와매체": "국어", "확률과통계": "수학", "미적분": "수학", "기하": "수학"}
SHORT = {"화작": "화법과작문", "언매": "언어와매체", "확통": "확률과통계", "미적": "미적분"}
FULL = {"국어": (76, 24), "수학": (74, 26)}   # (공통, 선택) 만점


def elective(name):
    name = "".join(name.split())
    name = SHORT.get(name, name)
    if name not in ELECTIVES:
        raise ValueError(f"모르는 선택과목: {name}")
    return name


def scores(full):
    """배점이 2·3·4점이라 1점과 (만점-1)점은 나올 수 없다."""
    return [0, *range(2, full - 1), full]


@dataclass
class Formula:
    elective: str
    a: float
    b: float
    c: float

    @property
    def area(self):
        return ELECTIVES[self.elective]

    def standard(self, common, elect):
        return math.floor(self.a * common + self.b * elect + self.c + .5 + 1e-9)

    def grid(self, cuts):
        """cuts {등급: 표준점수 컷} -> {선택 점수: {등급: 원점수 컷 또는 None}}"""
        xmax, ymax = FULL[self.area]
        out = {}
        for y in reversed(scores(ymax)):
            row = dict.fromkeys(range(1, 9))
            for x in reversed(scores(xmax)):
                t = self.standard(x, y)
                g = next((g for g in range(1, 9) if cuts.get(g) is not None and t >= cuts[g]), None)
                if g:
                    row[g] = x + y
            out[y] = row
        return out

    def raw_ranges(self):
        """{표준점수: (최저 원점수, 최고 원점수)}"""
        xmax, ymax = FULL[self.area]
        out = {}
        for x in scores(xmax):
            for y in scores(ymax):
                t = self.standard(x, y)
                lo, hi = out.get(t, (x + y, x + y))
                out[t] = min(lo, x + y), max(hi, x + y)
        return dict(sorted(out.items(), reverse=True))


def standard_cuts(dist, grades):
    """도수분포에서 바로 나오는 표준점수 등급컷."""
    cuts = {}
    for t, _ in dist:
        cuts[grades[t][0]] = t
    return {g: t for g, t in cuts.items() if g < 9}


def load_formulas(path):
    """CSV: 선택과목,a,b,c"""
    with open(path, encoding="utf-8-sig", newline="") as f:
        return [Formula(elective(r["선택과목"]), *(float(r[k]) for k in "abc")) for r in csv.DictReader(f)]


def load_samples(path):
    """CSV: 선택과목,공통,선택,표준점수 (성적표 한 장이 한 줄)"""
    with open(path, encoding="utf-8-sig", newline="") as f:
        return [(elective(r["선택과목"]), int(r["공통"]), int(r["선택"]), int(r["표준점수"])) for r in csv.DictReader(f)]


@dataclass
class Fit:
    formulas: dict     # {선택과목: Formula} 가능한 영역의 가운데
    vertices: list     # 가능한 영역의 끝점들 [{선택과목: Formula}]
    rejected: list     # 다른 표본과 함께 성립할 수 없는 표본(오타·위조 의심)

    def grid_ranges(self, name, cuts):
        """{선택 점수: {등급: 가능한 원점수 컷 집합}}. 표본이 적을수록 넓다."""
        grids = [v[name].grid(cuts) for v in [self.formulas, *self.vertices]]
        return {y: {g: {q[y][g] for q in grids} for g in range(1, 9)} for y in grids[0]}


def fit(samples, probes=60, seed=0):
    """영역 하나의 성적표 표본 -> Fit. 부등식 T-0.5 <= a*x + b*y + c < T+0.5 를 선형계획으로 푼다."""
    import numpy as np
    from scipy.optimize import linprog

    names = sorted({s[0] for s in samples})
    if len({ELECTIVES[n] for n in names}) != 1:
        raise ValueError("국어와 수학 표본은 따로 넣어야 합니다.")
    size = 1 + 2 * len(names)
    bounds = [(0.3, 2)] + [(0.3, 2), (0, 130)] * len(names)

    def rows(items):
        m = np.zeros((len(items), size))
        for i, (n, x, y, _) in enumerate(items):
            j = 1 + 2 * names.index(n)
            m[i, 0], m[i, j], m[i, j + 1] = x, y, 1
        return m, np.array([s[3] for s in items], float)

    def solve(items, objective, slack):
        m, t = rows(items)
        k = len(items) if slack else 0
        eye = np.eye(len(items))[:, :k]
        A = np.block([[m, -eye], [-m, -eye]])
        return linprog([*objective, *[1] * k], A_ub=A, b_ub=np.concatenate([t + .5 - 1e-6, .5 - t]),
                       bounds=bounds + [(0, None)] * k, method="highs")

    # 어긋난 정도의 합을 최소로 하고, 그래도 어긋나는 표본을 제외한다.
    good, bad = list(samples), []
    while good:
        r = solve(good, [0] * size, True)
        worst = max(range(len(good)), key=lambda i: r.x[size + i])
        if r.x[size + worst] <= 1e-7:
            break
        bad.append(good.pop(worst))
    if {s[0] for s in good} != set(names):
        raise ValueError("남은 표본이 없는 선택과목이 있습니다.")

    rng = random.Random(seed)
    corners = []
    for _ in range(probes):
        d = [rng.gauss(0, 1) * w for w in [70] + [22, 1] * len(names)]
        r = solve(good, d, False)
        if r.success:
            corners.append(r.x[:size])

    def formulas(v):
        return {n: Formula(n, v[0], v[1 + 2 * i], v[2 + 2 * i]) for i, n in enumerate(names)}

    return Fit(formulas(np.mean(corners, axis=0)), [formulas(v) for v in corners], bad)


def by_area(items, key=lambda s: s[0]):
    out = defaultdict(list)
    for s in items:
        out[ELECTIVES[key(s)]].append(s)
    return dict(out)
