# Protótipo do "Redesenhar com alta qualidade" (portável para VBA: só laços e listas)
import math
SUAV = 8

# ---------------- utilidades ----------------
def dist(a, b):
    return math.hypot(a[0] - b[0], a[1] - b[1])

def resample(pts, closed, step):
    """reamostra a polilinha com passo uniforme"""
    P = pts + ([pts[0]] if closed else [])
    out = [P[0]]
    acc = 0.0
    for i in range(1, len(P)):
        a, b = P[i - 1], P[i]
        L = dist(a, b)
        if L == 0:
            continue
        t = (step - acc) / L if acc > 0 else step / L
        pos = step - acc
        while pos <= L + 1e-12:
            out.append((a[0] + (b[0] - a[0]) * pos / L, a[1] + (b[1] - a[1]) * pos / L))
            pos += step
        acc = L - (pos - step)
        acc = (L - (pos - step))
        acc = L - (pos - step)
        acc = acc if acc < step else 0
        acc = L - (pos - step)
        # distância já percorrida desde o último ponto
        acc = L - (pos - step)
    if closed:
        if dist(out[-1], out[0]) < step * 0.5:
            out.pop()
    else:
        if dist(out[-1], P[-1]) > step * 0.3:
            out.append(P[-1])
        else:
            out[-1] = P[-1]
    return out

def resample2(pts, closed, step):
    P = pts + ([pts[0]] if closed else [])
    out = [P[0]]
    need = step
    for i in range(1, len(P)):
        a, b = P[i - 1], P[i]
        L = dist(a, b)
        pos = 0.0
        while L - pos >= need:
            pos += need
            out.append((a[0] + (b[0] - a[0]) * pos / L, a[1] + (b[1] - a[1]) * pos / L))
            need = step
        need -= (L - pos)
    if closed:
        if len(out) > 1 and dist(out[-1], out[0]) < step * 0.5:
            out.pop()
    else:
        if dist(out[-1], P[-1]) > step * 0.3:
            out.append(P[-1])
        else:
            out[-1] = P[-1]
    return out

def smooth(pts, closed, it):
    n = len(pts)
    for _ in range(it):
        q = []
        for i in range(n):
            if not closed and (i == 0 or i == n - 1):
                q.append(pts[i]); continue
            a = pts[(i - 1) % n]; b = pts[i]; c = pts[(i + 1) % n]
            q.append(((a[0] + 2 * b[0] + c[0]) / 4, (a[1] + 2 * b[1] + c[1]) / 4))
        pts = q
    return pts

def seg_dist(p, a, b):
    vx, vy = b[0] - a[0], b[1] - a[1]
    L2 = vx * vx + vy * vy
    if L2 == 0:
        return dist(p, a)
    t = ((p[0] - a[0]) * vx + (p[1] - a[1]) * vy) / L2
    t = max(0, min(1, t))
    return math.hypot(p[0] - a[0] - t * vx, p[1] - a[1] - t * vy)

def dp(pts, i0, i1, tol, keep):
    """Douglas-Peucker em índices (aberto)"""
    stack = [(i0, i1)]
    while stack:
        a, b = stack.pop()
        dm, im = -1, -1
        for i in range(a + 1, b):
            d = seg_dist(pts[i], pts[a], pts[b])
            if d > dm:
                dm, im = d, i
        if dm > tol:
            keep[im] = True
            stack.append((a, im)); stack.append((im, b))

def turn(a, b, c):
    """ângulo de giro em b (graus, 0 = reto)"""
    v1 = (b[0] - a[0], b[1] - a[1]); v2 = (c[0] - b[0], c[1] - b[1])
    l1 = math.hypot(*v1); l2 = math.hypot(*v2)
    if l1 == 0 or l2 == 0:
        return 0
    cs = (v1[0] * v2[0] + v1[1] * v2[1]) / (l1 * l2)
    return math.degrees(math.acos(max(-1, min(1, cs))))

# ---------------- ajustes ----------------
def fit_line(P):
    n = len(P)
    mx = sum(p[0] for p in P) / n; my = sum(p[1] for p in P) / n
    sxx = sum((p[0] - mx) ** 2 for p in P); syy = sum((p[1] - my) ** 2 for p in P)
    sxy = sum((p[0] - mx) * (p[1] - my) for p in P)
    ang = 0.5 * math.atan2(2 * sxy, sxx - syy)
    dx, dy = math.cos(ang), math.sin(ang)
    # orienta do primeiro para o último ponto
    if (P[-1][0] - P[0][0]) * dx + (P[-1][1] - P[0][1]) * dy < 0:
        dx, dy = -dx, -dy
    err = 0
    for p in P:
        e = abs(-(p[0] - mx) * dy + (p[1] - my) * dx)
        if e > err:
            err = e
    return (mx, my, dx, dy), err

def proj_line(L, p):
    mx, my, dx, dy = L
    t = (p[0] - mx) * dx + (p[1] - my) * dy
    return (mx + t * dx, my + t * dy)

def inter_lines(L1, L2):
    x1, y1, d1x, d1y = L1; x2, y2, d2x, d2y = L2
    den = d1x * d2y - d1y * d2x
    if abs(den) < 1e-9:
        return None
    t = ((x2 - x1) * d2y - (y2 - y1) * d2x) / den
    return (x1 + t * d1x, y1 + t * d1y)

def fit_circle(P):
    """Kasa: x²+y² + D x + E y + F = 0"""
    n = len(P)
    mx = sum(p[0] for p in P) / n; my = sum(p[1] for p in P) / n
    suu = suv = svv = suuu = svvv = suvv = svuu = 0
    for p in P:
        u = p[0] - mx; v = p[1] - my
        suu += u * u; suv += u * v; svv += v * v
        suuu += u * u * u; svvv += v * v * v; suvv += u * v * v; svuu += v * u * u
    det = suu * svv - suv * suv
    if abs(det) < 1e-12:
        return None, 1e18
    b1 = 0.5 * (suuu + suvv); b2 = 0.5 * (svvv + svuu)
    uc = (b1 * svv - b2 * suv) / det; vc = (suu * b2 - suv * b1) / det
    cx = uc + mx; cy = vc + my
    r = math.sqrt(uc * uc + vc * vc + (suu + svv) / n)
    err = 0
    for p in P:
        e = abs(math.hypot(p[0] - cx, p[1] - cy) - r)
        if e > err:
            err = e
    return (cx, cy, r), err

def arc_beziers(c, a0, sweep, rr):
    """arco do centro c, ângulo inicial a0, varredura sweep (rad, com sinal) -> lista de cúbicas"""
    cx, cy = c
    nseg = max(1, int(math.ceil(abs(sweep) / (math.pi / 2) - 1e-9)))
    d = sweep / nseg
    k = 4.0 / 3.0 * math.tan(d / 4)
    out = []
    for i in range(nseg):
        t0 = a0 + i * d; t1 = t0 + d
        p0 = (cx + rr * math.cos(t0), cy + rr * math.sin(t0))
        p3 = (cx + rr * math.cos(t1), cy + rr * math.sin(t1))
        p1 = (p0[0] - k * rr * math.sin(t0), p0[1] + k * rr * math.cos(t0))
        p2 = (p3[0] + k * rr * math.sin(t1), p3[1] - k * rr * math.cos(t1))
        out.append((p0, p1, p2, p3))
    return out

# --- Schneider (Graphics Gems) ---
def bez(b, t):
    u = 1 - t
    return (u ** 3 * b[0][0] + 3 * u * u * t * b[1][0] + 3 * u * t * t * b[2][0] + t ** 3 * b[3][0],
            u ** 3 * b[0][1] + 3 * u * u * t * b[1][1] + 3 * u * t * t * b[2][1] + t ** 3 * b[3][1])

def norm(v):
    l = math.hypot(*v)
    return (v[0] / l, v[1] / l) if l > 0 else (0, 0)

def chord_param(P):
    u = [0.0]
    for i in range(1, len(P)):
        u.append(u[-1] + dist(P[i], P[i - 1]))
    L = u[-1] if u[-1] > 0 else 1
    return [x / L for x in u]

def gen_bez(P, u, t1, t2):
    p0, p3 = P[0], P[-1]
    C = [[0, 0], [0, 0]]; X = [0, 0]
    for i, t in enumerate(u):
        b1 = 3 * t * (1 - t) ** 2; b2 = 3 * t * t * (1 - t)
        A1 = (t1[0] * b1, t1[1] * b1); A2 = (t2[0] * b2, t2[1] * b2)
        C[0][0] += A1[0] * A1[0] + A1[1] * A1[1]
        C[0][1] += A1[0] * A2[0] + A1[1] * A2[1]
        C[1][1] += A2[0] * A2[0] + A2[1] * A2[1]
        b0 = (1 - t) ** 3; b3 = t ** 3
        tmp = (P[i][0] - (p0[0] * (b0 + b1) + p3[0] * (b2 + b3)),
               P[i][1] - (p0[1] * (b0 + b1) + p3[1] * (b2 + b3)))
        X[0] += A1[0] * tmp[0] + A1[1] * tmp[1]
        X[1] += A2[0] * tmp[0] + A2[1] * tmp[1]
    C[1][0] = C[0][1]
    det = C[0][0] * C[1][1] - C[1][0] * C[0][1]
    a1 = a2 = 0
    if abs(det) > 1e-12:
        a1 = (X[0] * C[1][1] - X[1] * C[0][1]) / det
        a2 = (C[0][0] * X[1] - C[1][0] * X[0]) / det
    seg = dist(p0, p3)
    eps = 1e-6 * seg
    if a1 < eps or a2 < eps:
        a1 = a2 = seg / 3
    return (p0, (p0[0] + t1[0] * a1, p0[1] + t1[1] * a1), (p3[0] + t2[0] * a2, p3[1] + t2[1] * a2), p3)

def max_err(P, b, u):
    m, im = 0, len(P) // 2
    for i in range(1, len(P) - 1):
        q = bez(b, u[i])
        d = (q[0] - P[i][0]) ** 2 + (q[1] - P[i][1]) ** 2
        if d >= m:
            m, im = d, i
    return m, im

def reparam(P, b, u):
    out = []
    Q1 = [(3 * (b[i + 1][0] - b[i][0]), 3 * (b[i + 1][1] - b[i][1])) for i in range(3)]
    Q2 = [(2 * (Q1[i + 1][0] - Q1[i][0]), 2 * (Q1[i + 1][1] - Q1[i][1])) for i in range(2)]
    for i, t in enumerate(u):
        q = bez(b, t)
        uu = 1 - t
        q1 = (uu * uu * Q1[0][0] + 2 * uu * t * Q1[1][0] + t * t * Q1[2][0],
              uu * uu * Q1[0][1] + 2 * uu * t * Q1[1][1] + t * t * Q1[2][1])
        q2 = (uu * Q2[0][0] + t * Q2[1][0], uu * Q2[0][1] + t * Q2[1][1])
        num = (q[0] - P[i][0]) * q1[0] + (q[1] - P[i][1]) * q1[1]
        den = q1[0] ** 2 + q1[1] ** 2 + (q[0] - P[i][0]) * q2[0] + (q[1] - P[i][1]) * q2[1]
        out.append(t - num / den if abs(den) > 1e-12 else t)
    return out

def fit_cubic(P, t1, t2, tol, out, depth=0):
    if len(P) == 2:
        d = dist(P[0], P[1]) / 3
        out.append((P[0], (P[0][0] + t1[0] * d, P[0][1] + t1[1] * d), (P[1][0] + t2[0] * d, P[1][1] + t2[1] * d), P[1]))
        return
    u = chord_param(P)
    b = gen_bez(P, u, t1, t2)
    e, split = max_err(P, b, u)
    if e < tol * tol:
        out.append(b); return
    if e < (tol * 4) ** 2:
        for _ in range(6):
            u = reparam(P, b, u)
            b = gen_bez(P, u, t1, t2)
            e, split = max_err(P, b, u)
            if e < tol * tol:
                out.append(b); return
    if depth > 40 or len(P) < 4:
        out.append(b); return
    split = max(1, min(len(P) - 2, split))
    tc = norm((P[split - 1][0] - P[split + 1][0], P[split - 1][1] - P[split + 1][1]))
    fit_cubic(P[:split + 1], t1, tc, tol, out, depth + 1)
    fit_cubic(P[split:], (-tc[0], -tc[1]), t2, tol, out, depth + 1)

def tangent_at(P, i, k):
    """tangente média (direção de avanço) em torno de i"""
    a = P[max(0, i - k)]; b = P[min(len(P) - 1, i + k)]
    return norm((b[0] - a[0], b[1] - a[1]))

# ---------------- redesenho de um subcaminho ----------------
def redesenhar(pts, closed, tol, ang_canto=40, snap=3.0, usar_arcos=True, usar_retas=True, diag=None):
    """retorna lista de nós: [('M',p), ('L',p), ('C',c1,c2,p), ...] e se fechado"""
    n0 = len(pts)
    if diag is None:
        xs = [p[0] for p in pts]; ys = [p[1] for p in pts]
        diag = math.hypot(max(xs) - min(xs), max(ys) - min(ys))
    step = tol / 2
    P = resample2(pts, closed, step)
    if len(P) < 4:
        return None
    P = smooth(P, closed, SUAV)
    n = len(P)

    # 1) círculo inteiro
    if closed and usar_arcos:
        c, e = fit_circle(P)
        if c and e < tol * 1.2:
            cx, cy, r = c
            bz = arc_beziers((cx, cy), 0, 2 * math.pi, r)
            return [('M', bz[0][0])] + [('C', b[1], b[2], b[3]) for b in bz]

    # 2) vértices DP e cantos
    if closed:
        # começa no ponto mais distante do centro (sempre é um bom vértice)
        mx = sum(p[0] for p in P) / n; my = sum(p[1] for p in P) / n
        i0 = max(range(n), key=lambda i: (P[i][0] - mx) ** 2 + (P[i][1] - my) ** 2)
        P = P[i0:] + P[:i0]
        Q = P + [P[0]]
    else:
        Q = P[:]
    m = len(Q)
    keep = [False] * m
    keep[0] = keep[-1] = True
    dp(Q, 0, m - 1, tol, keep)
    V = [i for i in range(m) if keep[i]]
    # cantos = vértices DP com giro grande (medido em vizinhos a ~2*tol de distância)
    k = max(2, int(round(3 * tol / step)))
    def giro(i):
        if closed:
            a = Q[(i - k) % (m - 1)]; c = Q[(i + k) % (m - 1)]
        else:
            if i - k < 0 or i + k > m - 1:
                return 0
            a = Q[i - k]; c = Q[i + k]
        return turn(a, Q[i], c)
    def giro2(i, kk):
        if closed:
            a = Q[(i - kk) % (m - 1)]; c = Q[(i + kk) % (m - 1)]
        else:
            if i - kk < 0 or i + kk > m - 1:
                return 0
            a = Q[i - kk]; c = Q[i + kk]
        return turn(a, Q[i], c)
    def eh_canto_v(i):
        g1 = giro2(i, k)
        if g1 <= ang_canto:
            return False
        g2 = giro2(i, 2 * k)
        # canto de verdade: o giro não cresce quando se olha mais longe (curva cresce ~2x)
        return g2 < 1.45 * g1
    G = [giro2(i, k) for i in range(m - (1 if closed else 0))]
    nG = len(G)
    cantos = set()
    for i in range(nG):
        if not closed and (i < k or i > nG - 1 - k):
            continue
        g = G[i]
        if g <= ang_canto:
            continue
        maior = True
        for j in range(1, k + 1):
            a = G[(i - j) % nG] if closed else (G[i - j] if i - j >= 0 else 0)
            b = G[(i + j) % nG] if closed else (G[i + j] if i + j < nG else 0)
            if a > g or b > g or (b == g and j > 0 and False):
                maior = False; break
        if not maior:
            continue
        # empate (platô): fica com o primeiro
        if closed and G[(i - 1) % nG] == g:
            continue
        if giro2(i, 2 * k) < 1.45 * g:
            cantos.add(i)
    # 3) trechos entre cantos (índices em Q)
    if closed:
        cl = sorted(cantos)
        if not cl:
            cl = [0]
            sem_canto = True
        else:
            sem_canto = False
        spans = []
        for j in range(len(cl)):
            a = cl[j]; b = cl[(j + 1) % len(cl)]
            if b <= a:
                b += m - 1
            spans.append((a, b))
        def pt(i):
            return Q[i % (m - 1)]
    else:
        cl = [0] + sorted(cantos) + [m - 1]
        spans = [(cl[j], cl[j + 1]) for j in range(len(cl) - 1)]
        sem_canto = False
        def pt(i):
            return Q[i]

    # 4) cada trecho -> peças (reta / curva)
    pecas = []   # (tipo, lista de pontos, dados)
    Lmin = 6 * tol
    tolL = 0.45 * tol
    for (a, b) in spans:
        idx = list(range(a, b + 1))
        SP = [pt(i) for i in idx]
        if usar_retas and len(SP) >= 4:
            kp = [False] * len(SP); kp[0] = kp[-1] = True
            dp(SP, 0, len(SP) - 1, tol, kp)
            vv = [j for j in range(len(SP)) if kp[j]]
            apara = max(1, int(round(2.5 * tol / step)))
            def reta(j0, j1):
                if dist(SP[j0], SP[j1]) < Lmin:
                    return False
                a = j0 + apara; b = j1 - apara
                if b - a < 3:
                    a, b = j0, j1
                Lf, e = fit_line(SP[a:b + 1])
                if e > tolL:
                    return False
                # curva suave disfarçada de reta? (flecha do arco que melhor encaixa)
                Lf2, e = fit_line(SP[a:b + 1])
                c, ec = fit_circle(SP[a:b + 1])
                if c:
                    L = dist(SP[j0], SP[j1]); r = c[2]
                    # trecho de arco (raio comparável ao comprimento) não é reta
                    # o arco encaixa bem melhor que a reta e o raio não é enorme: é curva
                    if e > 0.02 * tol and e > 2.5 * ec and r < 10 * dist(SP[j0], SP[j1]):
                        return False
                return True
            marc = [[vv[t], vv[t + 1]] for t in range(len(vv) - 1) if reta(vv[t], vv[t + 1])]
            mg = []
            for r in marc:
                if mg and mg[-1][1] == r[0] and reta(mg[-1][0], r[1]):
                    mg[-1][1] = r[1]; continue
                mg.append(r)
        else:
            mg = []
        # monta as peças do trecho
        cur = 0
        for (j0, j1) in mg:
            if j0 > cur:
                pecas.append(['C', SP[cur:j0 + 1]])
            pecas.append(['L', SP[j0:j1 + 1]])
            cur = j1
        if cur < len(SP) - 1:
            pecas.append(['C', SP[cur:]])
        pecas[-1].append('canto_fim')  # marca: depois desta peça vem um canto
    if sem_canto and closed:
        pecas[-1].pop()   # sem canto: a última peça liga suave na primeira

    # 5) ajusta retas (com alinhamento H/V) e calcula os nós
    np_ = len(pecas)
    for p in pecas:
        if p[0] == 'L':
            pp = p[1]; ap = max(1, int(round(2.5 * tol / step)))
            if len(pp) - 2 * ap >= 4:
                pp = pp[ap:len(pp) - ap]
            Lf, e = fit_line(pp)
            mx, my, dx, dy = Lf
            ang = math.degrees(math.atan2(dy, dx))
            for alvo in (-180, -90, 0, 90, 180):
                if abs(ang - alvo) <= snap:
                    a = math.radians(alvo); dx, dy = round(math.cos(a)), round(math.sin(a))
            p.append(('linha', (mx, my, dx, dy)))
    def linha(p):
        for x in p[2:]:
            if isinstance(x, tuple) and x[0] == 'linha':
                return x[1]
        return None
    def eh_canto(i):
        p = pecas[i]
        return 'canto_fim' in p
    # nó entre peça i e i+1
    nos = []
    total = np_ if closed else np_ - 1
    for i in range(total):
        A = pecas[i]; B = pecas[(i + 1) % np_]
        pj = A[1][-1]
        LA, LB = linha(A), linha(B)
        if LA and LB:
            q = inter_lines(LA, LB)
            if q and dist(q, pj) < 6 * tol:
                pj = q
            else:
                pj = proj_line(LA, pj)
        elif LA:
            pj = proj_line(LA, pj)
        elif LB:
            pj = proj_line(LB, pj)
        nos.append(pj)
    if closed:
        ini = nos[-1]
        bounds = [(nos[i - 1] if i > 0 else ini, nos[i]) for i in range(np_)]
    else:
        p0 = pecas[0][1][0]; pn = pecas[-1][1][-1]
        if linha(pecas[0]): p0 = proj_line(linha(pecas[0]), p0)
        if linha(pecas[-1]): pn = proj_line(linha(pecas[-1]), pn)
        ends = [p0] + nos + [pn]
        bounds = [(ends[i], ends[i + 1]) for i in range(np_)]

    # 6) gera os segmentos
    out = [('M', bounds[0][0])]
    for i, p in enumerate(pecas):
        s0, s1 = bounds[i]
        if p[0] == 'L':
            out.append(('L', s1)); continue
        pts_c = [s0] + p[1][1:-1] + [s1]
        if len(pts_c) < 3:
            out.append(('L', s1)); continue
        # tangentes nas pontas: se a vizinha é reta e não há canto, segue a reta
        prev = pecas[i - 1] if (i > 0 or closed) else None
        nxt = pecas[(i + 1) % np_] if (i < np_ - 1 or closed) else None
        kk = max(2, int(round(2 * tol / step)))
        t1 = tangent_at(pts_c, 0, kk)
        t2 = tangent_at(pts_c, len(pts_c) - 1, kk)
        canto_ini = (prev is not None and eh_canto(i - 1 if i > 0 else np_ - 1)) or prev is None
        canto_fim = eh_canto(i) or nxt is None
        if prev is not None and not canto_ini:
            if linha(prev):
                l = linha(prev); t1 = (l[2], l[3])
            else:   # junção suave curva-curva: tangente pelos dois lados
                a = prev[1][max(0, len(prev[1]) - 1 - kk)]; b = p[1][min(len(p[1]) - 1, kk)]
                t1 = norm((b[0] - a[0], b[1] - a[1]))
        if nxt is not None and not canto_fim:
            if linha(nxt):
                l = linha(nxt); t2 = (l[2], l[3])
            else:
                a = p[1][max(0, len(p[1]) - 1 - kk)]; b = nxt[1][min(len(nxt[1]) - 1, kk)]
                t2 = norm((b[0] - a[0], b[1] - a[1]))
        # arco?
        if usar_arcos and len(pts_c) >= 6:
            c, e = fit_circle(pts_c)
            if c and e <= tol and c[2] < diag * 2:
                cx, cy, r = c
                a0 = math.atan2(s0[1] - cy, s0[0] - cx)
                # varredura acompanhando os pontos
                sw = 0; aprev = a0
                for q in pts_c[1:]:
                    aa = math.atan2(q[1] - cy, q[0] - cx)
                    d = aa - aprev
                    while d > math.pi: d -= 2 * math.pi
                    while d < -math.pi: d += 2 * math.pi
                    sw += d; aprev = aa
                # tangente do arco deve bater com a reta vizinha (se suave); senão Bézier
                bz = arc_beziers((cx, cy), a0, sw, r)
                # encaixa as pontas exatamente nos nós
                b0 = list(bz[0]); b0[0] = s0; bz[0] = tuple(b0)
                bl = list(bz[-1]); dx = s1[0] - bl[3][0]; dy = s1[1] - bl[3][1]
                bl[2] = (bl[2][0] + dx, bl[2][1] + dy); bl[3] = s1; bz[-1] = tuple(bl)
                ok = True
                if prev is not None and not canto_ini and linha(prev):
                    ta = norm((bz[0][1][0] - s0[0], bz[0][1][1] - s0[1]))
                    if ta[0] * t1[0] + ta[1] * t1[1] < math.cos(math.radians(8)): ok = False
                if nxt is not None and not canto_fim and linha(nxt):
                    tb = norm((s1[0] - bz[-1][2][0], s1[1] - bz[-1][2][1]))
                    if tb[0] * t2[0] + tb[1] * t2[1] < math.cos(math.radians(8)): ok = False
                if ok:
                    for b in bz:
                        out.append(('C', b[1], b[2], b[3]))
                    continue
        res = []
        fit_cubic(pts_c, t1, (-t2[0], -t2[1]), tol, res)
        for b in res:
            out.append(('C', b[1], b[2], b[3]))
    return out
