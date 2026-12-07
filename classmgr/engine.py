"""배정 엔진 (시뮬레이티드 어닐링)"""

import math

from .constants import AVOID_WEIGHT


class Engine:
    def __init__(self, n, k, rules, avoid_pairs, rng, together_groups=None):
        self.n, self.k, self.rng = n, k, rng

        load = [1.0] * n
        for r in rules:
            if r.load_extra is not None:
                for i, x in enumerate(r.load_extra):
                    load[i] += x
        self.load = load

        groups = {}
        for i, w in enumerate(load):
            groups.setdefault(round(w, 6), []).append(i)
        self.group_members = list(groups.values())
        self.group_of = [0] * n
        for gi, g in enumerate(self.group_members):
            for i in g:
                self.group_of[i] = gi

        self.blocks = [list(g) for g in (together_groups or []) if len(g) >= 2]
        self.block_of = [-1] * n
        for bi, g in enumerate(self.blocks):
            for i in g:
                self.block_of[i] = bi
        self.tpartners = [[] for _ in range(n)]
        for g in self.blocks:
            for x in range(len(g)):
                for y in range(x + 1, len(g)):
                    self.tpartners[g[x]].append((g[y], AVOID_WEIGHT))
                    self.tpartners[g[y]].append((g[x], AVOID_WEIGHT))
        self.has_tpairs = bool(self.blocks)
        self.swappable = [
            i for i in range(n)
            if self.block_of[i] < 0 and len(self.group_members[self.group_of[i]]) > 1
        ]

        self.raw = []
        for r in rules:
            for v, alpha, beta in r.channels:
                self.raw.append((v, alpha, beta, r.weight))

        self.graw = []
        for r in rules:
            if r.group_labels is not None:
                self.graw.append((r.group_labels, r.group_count, r.weight))

        self.partners = [[] for _ in range(n)]
        for r in rules:
            for i, j in r.pairs:
                self.partners[i].append((j, r.weight))
                self.partners[j].append((i, r.weight))
        for i, j in avoid_pairs:
            self.partners[i].append((j, AVOID_WEIGHT))
            self.partners[j].append((i, AVOID_WEIGHT))
        self.has_pairs = any(self.partners)

    def reset(self):
        n, k, rng = self.n, self.k, self.rng
        units = [[i] for i in range(n) if self.block_of[i] < 0] + [list(g) for g in self.blocks]
        rng.shuffle(units)
        units.sort(key=lambda u: -sum(self.load[i] for i in u))
        loads = [0.0] * k
        self.size = [0] * k
        self.cls = [0] * n
        for u in units:
            c = min(range(k), key=lambda c: (loads[c], self.size[c], rng.random()))
            for i in u:
                self.cls[i] = c
            loads[c] += sum(self.load[i] for i in u)
            self.size[c] += len(u)
        chs = []
        for v, alpha, beta, w in self.raw:
            T = [0.0] * k
            for i in range(n):
                T[self.cls[i]] += v[i]
            chs.append((v, alpha, beta, w, T))
        self.chs = chs
        grs = []
        for labels, ng, w in self.graw:
            counts = [[0] * k for _ in range(ng)]
            for i in range(n):
                if labels[i] >= 0:
                    counts[labels[i]][self.cls[i]] += 1
            grs.append((labels, counts, w))
        self.grs = grs

    def total_penalty(self):
        size, cls, k = self.size, self.cls, self.k
        pen = 0.0
        for v, alpha, beta, w, T in self.chs:
            for c in range(k):
                e = T[c] - alpha * size[c] - beta
                pen += w * e * e
        for labels, counts, w in self.grs:
            for row in counts:
                t = sum(row) / k
                for x in row:
                    pen += w * (x - t) ** 2
        for i in range(self.n):
            for j, w in self.partners[i]:
                if j > i and cls[i] == cls[j]:
                    pen += w
            for j, w in self.tpartners[i]:
                if j > i and cls[i] != cls[j]:
                    pen += w
        return pen

    def _pair_cost(self, s, c):
        cls = self.cls
        return sum(w for j, w in self.partners[s] if cls[j] == c)

    def _tcost(self, s, c):
        cls = self.cls
        return sum(w for j, w in self.tpartners[s] if cls[j] == c)

    def delta_swap(self, s1, s2):
        cls, size = self.cls, self.size
        a, b = cls[s1], cls[s2]
        d = 0.0
        for v, alpha, beta, w, T in self.chs:
            dv = v[s1] - v[s2]
            if dv == 0.0:
                continue
            ea = T[a] - alpha * size[a] - beta
            eb = T[b] - alpha * size[b] - beta
            d += 2.0 * w * dv * (eb - ea + dv)
        for labels, counts, w in self.grs:
            g1, g2 = labels[s1], labels[s2]
            if g1 == g2:
                continue
            if g1 >= 0:
                row = counts[g1]
                d += 2.0 * w * (row[b] - row[a] + 1)
            if g2 >= 0:
                row = counts[g2]
                d += 2.0 * w * (row[a] - row[b] + 1)
        if self.has_pairs:
            p1, p2 = self.partners[s1], self.partners[s2]
            if p1:
                d += self._pair_cost(s1, b) - self._pair_cost(s1, a)
                if p2:
                    for j, w in p1:
                        if j == s2:
                            d -= 2.0 * w
            if p2:
                d += self._pair_cost(s2, a) - self._pair_cost(s2, b)
        if self.has_tpairs:
            t1, t2 = self.tpartners[s1], self.tpartners[s2]
            if t1:
                d += self._tcost(s1, a) - self._tcost(s1, b)
                if t2:
                    for j, w in t1:
                        if j == s2:
                            d += 2.0 * w
            if t2:
                d += self._tcost(s2, b) - self._tcost(s2, a)
        return d

    def try_block(self, temp):
        rng, cls = self.rng, self.cls
        blk = self.blocks[rng.randrange(len(self.blocks))]
        a = cls[blk[0]]
        if any(cls[x] != a for x in blk):
            return
        b = rng.randrange(self.k - 1)
        if b >= a:
            b += 1
        used, swaps = set(), []
        for x in blk:
            g = self.group_members[self.group_of[x]]
            y = None
            for _ in range(40):
                c = g[rng.randrange(len(g))]
                if cls[c] == b and self.block_of[c] < 0 and c not in used:
                    y = c
                    break
            if y is None:
                return
            used.add(y)
            swaps.append((x, y))
        d = 0.0
        for x, y in swaps:
            d += self.delta_swap(x, y)
            self.apply_swap(x, y)
        keep = d < -1e-9 or (
            temp > 0.0 and (d <= 0.0 or (d < temp * 30.0 and rng.random() < math.exp(-d / temp)))
        )
        if not keep:
            for x, y in reversed(swaps):
                self.apply_swap(x, y)

    def apply_swap(self, s1, s2):
        cls = self.cls
        a, b = cls[s1], cls[s2]
        for v, alpha, beta, w, T in self.chs:
            dv = v[s1] - v[s2]
            if dv != 0.0:
                T[a] -= dv
                T[b] += dv
        for labels, counts, w in self.grs:
            g1, g2 = labels[s1], labels[s2]
            if g1 == g2:
                continue
            if g1 >= 0:
                counts[g1][a] -= 1
                counts[g1][b] += 1
            if g2 >= 0:
                counts[g2][b] -= 1
                counts[g2][a] += 1
        cls[s1], cls[s2] = b, a

    def anneal(self, iterations, progress=None):
        rng = self.rng
        cls = self.cls
        swappable = self.swappable
        blocks = self.blocks
        if not swappable and not blocks:
            if progress:
                progress(1.0)
            return
        group_members, group_of = self.group_members, self.group_of
        m = len(swappable)
        block_prob = 0.0 if not blocks else (1.0 if not swappable else 0.06)
        rand, randrange, exp = rng.random, rng.randrange, math.exp

        block_of = self.block_of

        def propose():
            s1 = swappable[randrange(m)]
            g = group_members[group_of[s1]]
            s2 = g[randrange(len(g))]
            if block_of[s2] >= 0:
                s2 = s1
            return s1, s2

        samples = []
        for _ in range(400 if swappable else 0):
            s1, s2 = propose()
            if cls[s1] != cls[s2]:
                d = self.delta_swap(s1, s2)
                if d > 0:
                    samples.append(d)
        samples.sort()
        med = samples[len(samples) // 2] if samples else 1.0
        t0 = max(med * 0.5, 1e-6)
        ratio = 0.002

        report_every = max(1, iterations // 50)
        for it in range(iterations):
            if progress and it % report_every == 0:
                progress(it / iterations)
            temp = t0 * ratio ** (it / iterations)
            if block_prob and (block_prob >= 1.0 or rand() < block_prob):
                self.try_block(temp)
                continue
            s1, s2 = propose()
            if cls[s1] == cls[s2]:
                continue
            d = self.delta_swap(s1, s2)
            if d <= 0.0 or (d < temp * 30.0 and rand() < exp(-d / temp)):
                self.apply_swap(s1, s2)

        for _ in range(iterations // 2):
            if block_prob and (block_prob >= 1.0 or rand() < block_prob):
                self.try_block(0.0)
                continue
            s1, s2 = propose()
            if cls[s1] == cls[s2]:
                continue
            if self.delta_swap(s1, s2) < -1e-9:
                self.apply_swap(s1, s2)
        if progress:
            progress(1.0)

    def solve(self, iterations, restarts=1, progress=None):
        best_cls, best_pen = None, None
        for r in range(restarts):
            self.reset()
            sub = None
            if progress:
                sub = lambda f, r=r: progress((r + f) / restarts)
            self.anneal(iterations, sub)
            pen = self.total_penalty()
            if best_pen is None or pen < best_pen:
                best_pen, best_cls = pen, list(self.cls)
        return best_cls, best_pen
