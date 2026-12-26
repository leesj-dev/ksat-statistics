"""도수분포 읽기 + (평균, 표준편차, 표점 증발) 추정 엔진.

표준점수 T = 반올림(scale * (원점수 - m) / s + center) 이다. a = scale/s, b = center - a*m 으로
두면 T = 반올림(a*r + b) 이므로, 같은 "원점수 -> 표준점수" 대응을 주는 (a, b)는 볼록다각형
하나를 이룬다. 원점수를 하나씩 내려가며 다각형을 잘라 가면, 도수분포와 모순되지 않는 대응을
하나도 빠짐없이 열거할 수 있다(0.01 단위 격자 탐색에서 생기는 누락이 없다).
"""
import math
import re
from dataclasses import dataclass, field
from pathlib import Path

import numpy as np
import openpyxl

GRADE_LIMITS = (0.04, 0.11, 0.23, 0.40, 0.60, 0.77, 0.89, 0.96)


# ---------------------------------------------------------------- 도수분포 읽기
def normalize(name):
    """'물리학  I', '물리학Ⅰ', '물리학 1' 처럼 파일마다 다른 표기를 하나로 맞춘다."""
    name = re.sub(r"\s+", "", str(name)).replace("Ⅱ", "II").replace("Ⅰ", "I")
    name = re.sub(r"^(물리학|화학|생명과학|지구과학)1$", r"\1I", name)
    name = re.sub(r"^(물리학|화학|생명과학|지구과학)2$", r"\1II", name)
    return re.sub(r"[·ㆍ・‧]", "·", name)


def _number(v):
    """2025학년도 파일처럼 표준점수가 문자열('79')로 들어 있어도 숫자로 읽는다."""
    return int(v) if isinstance(v, str) and v.strip().isdigit() else v


def load_distributions(path):
    """평가원 도수분포 xlsx -> {과목: [(표준점수, 인원), ...]} (표준점수 내림차순).

    셀 주소가 아니라 '표준점수' 머리글을 찾아 읽으므로 시트 구성이 달라도 된다.
    누적 인원과 '계'까지 맞춰 보고, 어긋나면 멈춘다.
    """
    dist, total, cum = {}, {}, {}
    for ws in openpyxl.load_workbook(path, data_only=True):
        rows = list(ws.iter_rows(values_only=True))
        blocks = {}
        for i, row in enumerate(rows):
            for c, v in enumerate(row):
                if v == "표준점수" and i and rows[i - 1][c]:
                    blocks[c] = normalize(rows[i - 1][c])
            for c, name in blocks.items():
                if c + 3 >= len(row):
                    continue
                score, count = _number(row[c]), _number(row[c + 3])
                if score == "계":
                    total[name] = int(count)
                elif isinstance(score, (int, float)) and isinstance(count, (int, float)):
                    dist.setdefault(name, []).append((int(score), int(count)))
                    cum[name] = cum.get(name, 0) + int(count)
                    given = _number(row[c + 4]) if c + 4 < len(row) else None
                    if isinstance(given, (int, float)) and int(given) != cum[name]:
                        raise ValueError(f"{name} 표준점수 {score}: 누적 인원이 맞지 않습니다.")
    if not dist:
        raise ValueError(f"{path}: 도수분포 표를 찾지 못했습니다.")
    for name, d in dist.items():
        if any(x[0] <= y[0] for x, y in zip(d, d[1:])):
            raise ValueError(f"{name}: 표준점수가 내림차순이 아닙니다.")
        if name in total and total[name] != cum[name]:
            raise ValueError(f"{name}: 인원 합계 {cum[name]}가 '계' {total[name]}와 다릅니다.")
    return dist


# ---------------------------------------------------------------- 시험 체제
@dataclass(frozen=True)
class Scale:
    raws: tuple          # 나올 수 있는 원점수 (오름차순)
    scale: int
    center: int
    bias: dict = field(default_factory=dict)   # 원점수별 인원 편향(log)
    noise: dict = field(default_factory=dict)  # 원점수별 인원 잡음(log 표준편차)


# 원점수별 인원의 로그가 매끄러운 곡선에서 벗어나는 정도(0~50점). data/의 도수분포만으로 EM 적합했고
# 다른 기관의 등급컷은 쓰지 않았다. 동점화가 없어 정답을 아는 10개 과목은 검증용으로 빼 두었다.
# 46점이 유난히 적고, 저득점은 한 번호로 찍는 점수 때문에 들쭉날쭉하다.
_BIAS = {
    "사탐": (
        .00, .00, -.94, -1.08, -.78, .00, -.20, .41, .45, .38, .70, .46, .63, .47, .33, .31, .18,
        .15, .07, .03, .02, -.03, -.01, -.05, -.04, -.03, -.05, -.01, -.05, .00, -.02, -.01, .03, -.02,
        .08, .01, .02, .14, -.02, .15, .09, -.04, .27, -.27, .02, .28, -1.24, .19, -.29, .00, .03,
    ),
    "과탐I": (
        .00, .00, -.93, -1.18, -.70, -.12, -.26, .41, .36, .50, .70, .41, .56, .46, .35, .32, .19,
        .18, .08, .07, .02, -.04, .00, -.08, -.03, -.07, -.06, -.01, -.08, .03, -.04, -.01, .10, -.04,
        .14, .06, .06, .24, -.06, .22, .11, -.12, .31, -.41, -.06, .16, -1.78, .08, -.68, .00, -.18,
    ),
    "과탐II": (
        .00, .00, -1.02, -1.15, -.76, -.13, -.24, .37, .50, .50, .82, .57, .58, .57, .39, .38, .19,
        .19, .10, .05, .02, -.03, -.01, -.06, -.04, -.05, -.07, -.03, -.05, -.04, -.01, -.05, .06, -.03,
        .08, .05, .06, .24, -.04, .23, .12, -.09, .36, -.29, .07, .31, -1.34, .29, -.41, .00, .19,
    ),
}
_NOISE = (
    .38, .22, .23, .24, .27, .30, .33, .35, .36, .36, .36, .34, .31, .28, .25, .21, .16,
    .13, .10, .08, .07, .06, .06, .06, .06, .06, .07, .07, .08, .08, .09, .10, .11, .12,
    .13, .15, .16, .18, .20, .23, .26, .29, .34, .38, .43, .47, .51, .54, .54, .56, .58,
)
_ROUGHNESS = 2e-4     # 매끄러운 곡선이 휘는 정도 (50점 눈금)


def _noise(r, top):
    """만점이 50점이 아닌 시험은 50점 눈금으로 옮겨 읽는다."""
    x = 50 * r / top
    i = min(int(x), 49)
    return _NOISE[i] + (_NOISE[i + 1] - _NOISE[i]) * (x - i)


def _scale(raws, scale, center, bias=None):
    return Scale(tuple(raws), scale, center, bias or {}, {r: _noise(r, raws[-1]) for r in raws})


# 2015 개정(2022~2027학년도) 탐구: 20문항 2·3점, 50점 만점 -> 1점과 49점은 나올 수 없다.
_RAWS = [0, *range(2, 49), 50]
_BY_GROUP = {g: _scale(_RAWS, 10, 50, dict(enumerate(b))) for g, b in _BIAS.items()}
TAMGU = _BY_GROUP["사탐"]
# 전원 정답 처리로 나올 수 있는 원점수가 달라진 과목. {(파일 이름 앞 네 자리, 과목): 체제}
SPECIAL = {
    # 20번(2점)을 모두 맞은 것으로 처리(2021-12-15 재채점). 최저 2점이고 3점과 49점은 나올 수 없다.
    ("2211", "생명과학II"): _scale([2, *range(4, 49), 50], 10, 50, dict(enumerate(_BIAS["과탐II"]))),
}


def tamgu_scale(path, name):
    group = "과탐II" if name.endswith("II") else "과탐I" if name.endswith("I") else "사탐"
    return SPECIAL.get((Path(path).name[:4], name), _BY_GROUP[group])


# 2028학년도~ (선택과목 폐지). 실제 자료가 아직 없어 원점수별 편향 보정 없이 쓴다.
TAMGU_2028 = _scale([0, *[x / 2 for x in range(3, 98)], 50], 10, 50)   # 1.5·2·2.5점
KORMATH_2028 = _scale([0, *range(2, 99), 100], 20, 100)


# ---------------------------------------------------------------- 후보 열거
def _clip(poly, a, b, c):
    """볼록다각형에서 a*x + b*y + c >= 0 인 쪽만 남긴다."""
    out = []
    for p, q in zip(poly, poly[1:] + poly[:1]):
        u, v = a * p[0] + b * p[1] + c, a * q[0] + b * q[1] + c
        if u >= 0:
            out.append(p)
        if u * v < 0:
            t = u / (u - v)
            out.append((p[0] + t * (q[0] - p[0]), p[1] + t * (q[1] - p[1])))
    return out


def _band(poly, r, t):
    """a*r + b 가 [t-0.5, t+0.5) 로 반올림되는 영역."""
    return _clip(_clip(poly, r, 1, 0.5 - t), -r, -1, t + 0.5)


def _area(poly):
    return abs(sum(p[0] * q[1] - q[0] * p[1] for p, q in zip(poly, poly[1:] + poly[:1]))) / 2


def enumerate_cells(observed, raws, max_unseen=0):
    """[(다각형, {원점수: 표준점수}, 빈 표준점수 수)].

    도수분포에 있는 표준점수는 모두 어떤 원점수에 대응해야 한다. 거꾸로 대응은 되는데
    도수분포에 없는 표준점수(그 점수를 받은 사람이 0명)는 max_unseen개까지 허용한다.
    """
    seen, hi, lo = set(observed), max(observed), min(observed)
    box = [(0.05, -60), (4, -60), (4, 110), (0.05, 110)]
    first = _band(_band(box, raws[-1], hi), raws[0], lo)
    if len(first) < 3:
        return []
    state = [(first, ((raws[-1], hi),), 0)]
    for r in reversed(raws[1:-1]):
        nxt = []
        for poly, done, unseen in state:
            above = done[-1][1]
            vals = [a * r + b for a, b in poly]
            for t in range(math.floor(min(vals) + .5), math.floor(max(vals) + .5) + 1):
                n = unseen + (t not in seen)
                if n > max_unseen or any(z in seen for z in range(t + 1, above)):
                    continue
                part = _band(poly, r, t)
                if len(part) > 2 and _area(part) > 1e-12:
                    nxt.append((part, done + ((r, t),), n))
        state = nxt
    return [(p, dict(d + ((raws[0], lo),)), n) for p, d, n in state
            if not any(z in seen for z in range(lo + 1, d[-1][1]))]


def _groups(mapping):
    g = {}
    for r in sorted(mapping):
        g.setdefault(mapping[r], []).append(r)
    return sorted(g.items())


def moments_agree(poly, mapping, counts, sc):
    """대응대로 인원을 원점수에 되돌렸을 때의 평균·표준편차가 다각형 안에 들 수 있는가.

    겹친 원점수끼리 인원을 어떻게 나누는지는 모르므로 (E[r], E[r^2])가 움직일 수 있는
    영역(선분들의 민코프스키 합)과 다각형이 만나는지를 분리축으로 판정한다. 필요조건이라
    참인 대응을 버리지 않는다.
    """
    n = sum(counts.values())
    cx = cy = 0
    gens = []
    for t, rs in _groups(mapping):
        w, lo, hi = counts.get(t, 0) / n, rs[0], rs[-1]
        cx += w * (lo + hi) / 2
        cy += w * (lo * lo + hi * hi) / 2
        if hi > lo and w:
            gens.append((w * (hi - lo) / 2, w * (hi * hi - lo * lo) / 2))
    pts = []
    for a, b in poly:
        m, s = (sc.center - b) / a, sc.scale / a
        pts.append((m, s * s + m * m))
    edges = gens + [(q[0] - p[0], q[1] - p[1]) for p, q in zip(pts, pts[1:] + pts[:1])]
    for dx, dy in edges:
        size = math.hypot(dx, dy)
        if size < 1e-12:
            continue
        x, y = -dy / size, dx / size
        mid = cx * x + cy * y
        half = sum(abs(g[0] * x + g[1] * y) for g in gens) + 0.005  # 평균·표준편차의 반올림 여유
        v = [p[0] * x + p[1] * y for p in pts]
        if min(v) > mid + half or max(v) < mid - half:
            return False
    return True


# ---------------------------------------------------------------- 후보 순위


def _prior(sc):
    """원점수별 log(인원)의 사전분포 (평균, 공분산): 매끄러운 곡선 + 편향 + 원점수별 잡음."""
    r = np.array(sc.raws, float)
    x = 50 * r / r[-1]
    lo, hi = np.minimum.outer(x, x), np.maximum.outer(x, x)
    cov = 25 + .04 * np.outer(x - 25, x - 25) + _ROUGHNESS * lo ** 2 * (3 * hi - lo) / 6
    cov += np.diag([sc.noise[v] ** 2 for v in sc.raws])
    cov[0, 0] += 1                                    # 최저점(백지·한 번호 찍기)은 이웃과 이어지지 않는다
    return np.array([sc.bias.get(v, 0) for v in sc.raws]), cov


# 표준정규분포를 고르게 대표하는 점과, 삼각형을 64등분한 작은 삼각형들의 무게중심
_NORMAL = np.array([(math.sqrt(-2 * math.log(1 - (i + .5) / 32)) * f(math.pi * (2 * j + i % 2) / 32))
                    for i in range(32) for j in range(32) for f in (math.cos, math.sin)]).reshape(-1, 2)
_TRIANGLE = np.array([(1 - (i + j + c) / 8, (i + c / 2) / 8, (j + c / 2) / 8)
                      for c in (2 / 3, 4 / 3) for i in range(8) for j in range(8) if i + j + c < 8])


def _inside(poly, mean, cov, sc):
    """(평균, 표준편차) ~ N(mean, cov)가 이 대응의 영역에 들어갈 확률."""
    p = np.array([((sc.center - b) / a, sc.scale / a) for a, b in poly])
    q = mean + _NORMAL @ np.linalg.cholesky(cov).T
    ok = np.ones(len(q), bool)
    e = np.roll(p, -1, 0) - p
    turn = np.sign(sum(np.cross(np.append(u - p[0], 0), np.append(v - p[0], 0))[2] for u, v in zip(p[1:], p[2:])))
    for u, d in zip(p, e):
        ok &= turn * (d[0] * (q[:, 1] - u[1]) - d[1] * (q[:, 0] - u[0])) >= 0
    if ok.mean() > .08:
        return ok.mean()
    # 영역이 좁으면 표본이 거의 안 들어가므로 영역 위에서 밀도를 직접 적분한다.
    inv, total = np.linalg.inv(cov), 0
    for u, v in zip(p[1:], p[2:]):
        area = abs((u[0] - p[0][0]) * (v[1] - p[0][1]) - (u[1] - p[0][1]) * (v[0] - p[0][0])) / 2
        z = _TRIANGLE @ np.array([p[0], u, v]) - mean
        total += area * np.exp(-np.einsum("ij,jk,ik->i", z, inv, z) / 2).mean()
    return min(1, total / (2 * math.pi * math.sqrt(np.linalg.det(cov))))


def log_score(poly, mapping, counts, sc, prior=None):
    """이 대응이 참일 때 도수분포가 이렇게 나올 로그 확률.

    (1) 표준점수별 인원이 매끄러운 원점수 분포에서 나올 확률과, (2) 겹친 인원을 원점수별로 나눠
    계산한 평균·표준편차가 바로 이 대응을 만드는 영역에 들 확률의 곱이다. 평가원은 평균·표준편차를
    반올림하지 않고 쓰므로(동점화가 없는 과목에서 확인) (2)가 강한 조건이 된다.
    """
    base, cov = prior or _prior(sc)
    n = sum(counts.values())
    raws = np.array(sorted(mapping), float)
    at = {r: i for i, r in enumerate(sorted(mapping))}
    keep = [i for i, r in enumerate(sc.raws) if r in mapping]
    base, cov = base[keep], cov[np.ix_(keep, keep)]
    groups = [([at[r] for r in rs], counts.get(t, 0)) for t, rs in _groups(mapping)]
    seen = [(j, c) for j, c in groups if c > 0]
    y, noise = np.log([c for _, c in seen]), np.diag([1 / c for _, c in seen])
    z = np.zeros(len(raws))                           # 원점수별 log(인원)
    for j, c in groups:
        z[j] = math.log(max(c, .5) / len(j))
    for _ in range(3):                                # log(합)을 현재 추정값에서 선형화하며 반복
        A, shift = np.zeros((len(seen), len(raws))), np.zeros(len(seen))
        for i, (j, _) in enumerate(seen):
            w = np.exp(z[j] - z[j].max())
            w /= w.sum()
            A[i, j], shift[i] = w, -(w * np.log(np.maximum(w, 1e-300))).sum()
        L = np.linalg.cholesky(A @ cov @ A.T + noise)
        u, H = np.linalg.solve(L, y - shift - A @ base), np.linalg.solve(L, A @ cov)
        z = base + H.T @ u
    score = -(u @ u) / 2 - np.log(np.diag(L)).sum() - len(seen) * math.log(2 * math.pi) / 2
    score -= sum(min(30, np.exp(z[j]).sum()) for j, c in groups if not c)   # 아무도 받지 않은 표준점수
    m1 = m2 = 0
    J = np.zeros((2, len(raws)))                      # 배분이 바뀔 때 (E[r], E[r^2])의 변화
    for j, c in seen:
        w, v = np.exp(z[j] - z[j].max()), np.stack([raws[j], raws[j] ** 2])
        w /= w.sum()
        e = v @ w
        m1, m2 = m1 + c / n * e[0], m2 + c / n * e[1]
        J[:, j] += c / n * w * (v - e[:, None])
    sd = math.sqrt(m2 - m1 * m1)
    J = np.array([[1, 0], [-m1 / sd, .5 / sd]]) @ J
    spread = J @ (cov - H.T @ H) @ J.T + np.eye(2) * 7e-4 ** 2
    return score + math.log(_inside(poly, np.array([m1, sd]), spread, sc) + 1e-30)


@dataclass
class Candidate:
    poly: list
    mapping: dict
    prob: float
    sc: Scale

    def _ms(self):
        return [((self.sc.center - b) / a, self.sc.scale / a) for a, b in self.poly]

    @property
    def mean_range(self):
        v = [m for m, _ in self._ms()]
        return min(v), max(v)

    @property
    def sd_range(self):
        v = [s for _, s in self._ms()]
        return min(v), max(v)

    def reproduces(self, m, s):
        return all(math.floor(self.sc.scale * (r - m) / s + self.sc.center + .5 + 1e-9) == t
                   for r, t in self.mapping.items())

    @property
    def point(self):
        """이 대응을 그대로 재현하는 대표 (평균, 표준편차). 가능하면 소수 둘째 자리."""
        a = sum(p[0] for p in self.poly) / len(self.poly)
        b = sum(p[1] for p in self.poly) / len(self.poly)
        m, s = (self.sc.center - b) / a, self.sc.scale / a
        for digits in (2, 3, 4, 6):
            step = 10 ** -digits
            near = sorted((abs(i) + abs(j), i, j) for i in range(-3, 4) for j in range(-3, 4))
            for _, i, j in near:
                p = round(m + i * step, digits), round(s + j * step, digits)
                if self.reproduces(*p):
                    return p
        return m, s


def percent(p):
    """확률 표기. 작은 가능성이 0%, 아주 높은 확률이 100%로 보이지 않게 한다."""
    return "<1%" if p < .01 else ">99%" if .99 < p < .9995 else f"{p:.0%}"


def grade_table(dist):
    """{표준점수: (등급, 백분위, 누적 인원)}. 자기 위 누적 비율이 등급 한계 미만이면 그 등급."""
    n, above, out = sum(c for _, c in dist), 0, {}
    for t, c in dist:
        grade = 1 + sum(above >= lim * n for lim in GRADE_LIMITS)
        out[t] = grade, math.floor(100 * (1 - (above + c / 2) / n) + .5), above + c
        above += c
    return out


def raw_cuts(mapping, grades):
    """{등급: 원점수 컷 또는 None(등급 블랭크)}. 1~8등급."""
    cuts = dict.fromkeys(range(1, 9))
    for r, t in mapping.items():
        if t in grades and grades[t][0] < 9:
            g = grades[t][0]
            cuts[g] = r if cuts[g] is None else min(r, cuts[g])
    return cuts


@dataclass
class Estimate:
    dist: list
    cells: int                # 도수분포와 모순되지 않는 전체 대응 수
    candidates: list          # 확률 순. 합이 keep을 넘을 때까지
    grades: dict

    @property
    def best(self):
        return self.candidates[0]

    @property
    def merged(self):
        """[(표준점수, [원점수...])] 표점 증발(동점화) 위치."""
        return [(t, rs) for t, rs in _groups(self.best.mapping) if len(rs) > 1]

    def alternatives(self):
        """{원점수: {표준점수: 확률}} 후보끼리 갈리는 원점수만."""
        out = {}
        z = sum(c.prob for c in self.candidates)
        for r in sorted({r for c in self.candidates for r in c.mapping}, reverse=True):
            p = {}
            for c in self.candidates:
                p[c.mapping.get(r)] = p.get(c.mapping.get(r), 0) + c.prob / z
            if len(p) > 1:
                out[r] = dict(sorted(p.items(), key=lambda kv: -kv[1]))
        return out

    def cuts(self):
        """{등급: (1순위 컷, {가능한 컷: 확률})}"""
        z = sum(c.prob for c in self.candidates)
        table = [(raw_cuts(c.mapping, self.grades), c.prob / z) for c in self.candidates]
        out = {}
        for g in range(1, 9):
            p = {}
            for cut, w in table:
                p[cut[g]] = p.get(cut[g], 0) + w
            out[g] = table[0][0][g], dict(sorted(p.items(), key=lambda kv: -kv[1]))
        return out


def estimate(dist, sc=TAMGU, keep=0.999, bottoms=None):
    """bottoms: 최저 원점수 후보. 기본은 0점이며, 응시자가 적거나(0점자가 없을 수 있음)
    0점으로 풀리지 않으면(전원 정답 문항 등) 조금 높은 점수도 함께 본다."""
    counts, n = dict(dist), sum(c for _, c in dist)
    if bottoms is None:
        bottoms = sc.raws[:6] if n < 10000 else sc.raws[:1]
    for tries in (bottoms, sc.raws[:8]):
        found = []
        for limit in range(0, 40):
            for low in tries:
                raws = tuple(r for r in sc.raws if r >= low)
                found += [c for c in enumerate_cells(list(counts), raws, limit) if c[2] == limit]
            # 빈 표준점수가 더 적은 해가 있으면 두 개 많은 것까지만 함께 비교한다.
            if found and limit >= min(c[2] for c in found) + (2 if n < 10000 else 0):
                break
        if found:
            break
    else:
        raise ValueError("도수분포를 만족하는 평균·표준편차가 없습니다.")
    found = [c for c in found if moments_agree(c[0], c[1], counts, sc)] or found
    prior = _prior(sc)
    logs = [log_score(p, m, counts, sc, prior) - 2 * low_penalty(m, sc) for p, m, _ in found]
    top = max(logs)
    weights = [math.exp(x - top) for x in logs]
    z = sum(weights)
    cands = sorted((Candidate(p, m, w / z, sc) for (p, m, _), w in zip(found, weights)), key=lambda c: -c.prob)
    kept, acc = [], 0
    for c in cands:
        kept.append(c)
        acc += c.prob
        if acc >= keep:
            break
    return Estimate(dist, len(found), kept, grade_table(dist))


def low_penalty(mapping, sc):
    """최저점이 0점이 아니라고 가정할수록 감점."""
    return sc.raws.index(min(mapping))
