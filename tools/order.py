"""Thu tu cat (Cutting Order) - ban mau Python cua thuat toan dua vao macro VBA.
Che do: 0 None, 1 Reduce Feed, 2 Reduce Travel, 3 Strip Mode; insides = cat phan trong truoc.
Toa do vao la toa do tho cua Corel (x,y); truc bang tai gx = oy1 - y  ->  'tien' = y giam.
"""
import math


def bbox(p):
    xs = [q[0] for q in p]; ys = [q[1] for q in p]
    return (min(xs), max(xs), min(ys), max(ys))


def is_closed(p):
    return len(p) >= 4 and p[0] == p[-1]


def pip(x, y, poly):
    """diem (x,y) trong da giac dong (ray casting)"""
    inside = False
    n = len(poly) - 1
    j = n - 1
    for i in range(n):
        xi, yi = poly[i]; xj, yj = poly[j]
        if (yi > y) != (yj > y):
            if x < (xj - xi) * (y - yi) / (yj - yi) + xi:
                inside = not inside
        j = i
    return inside


def containment(paths):
    """tra ve list cap (i, j): duong j nam trong duong dong i"""
    bb = [bbox(p) for p in paths]
    pairs = []
    for i, pi in enumerate(paths):
        if not is_closed(pi):
            continue
        a = bb[i]
        for j, pj in enumerate(paths):
            if i == j:
                continue
            b = bb[j]
            if b[0] >= a[0] and b[1] <= a[1] and b[2] >= a[2] and b[3] <= a[3]:
                # bbox bang nhau (vd 2 duong trung nhau) -> khong coi la long nhau
                if a == b:
                    continue
                # diem dau cua j (hoac diem giua neu nam tren bien) nam trong i
                ok = False
                for q in (pj[0], pj[len(pj) // 2]):
                    if pip(q[0], q[1], pi):
                        ok = True
                        break
                if ok:
                    pairs.append((i, j))
    return pairs


def order(paths, mode, insides, band_w=5600, feed_org=0, rev_ok=True, feed_win=2000):
    """tra ve (thu_tu, dao_chieu). thu_tu = list chi so; dao_chieu[i] True neu cat nguoc."""
    n = len(paths)
    if mode == 0 and not insides:
        return list(range(n)), [False] * n
    bb = [bbox(p) for p in paths]
    # duong 'khung' bao tat ca cac duong con lai -> luon cat cuoi cung (khi doi thu tu)
    last = -1
    best = -1
    for i in range(n):
        if is_closed(paths[i]):
            a = bb[i]
            if all(bb[j][0] >= a[0] and bb[j][1] <= a[1] and bb[j][2] >= a[2] and bb[j][3] <= a[3]
                   for j in range(n) if j != i):
                area = (a[1] - a[0]) * (a[3] - a[2])
                if area > best:
                    best = area; last = i
    pending = [0] * n
    kids = {}
    if insides:
        for i, j in containment(paths):
            pending[i] += 1
            kids.setdefault(j, []).append(i)
    done = [False] * n
    rev = [False] * n
    res = []
    # toa do tien: gx = -y (nho = som)
    home = (min(b[0] for b in bb), max(b[3] for b in bb))   # goc (gx=0, gy=0)
    cur = home

    def feed_key(i):
        return -bb[i][3]

    def snake_key(i):
        # dai theo truc tien
        cy = (bb[i][2] + bb[i][3]) / 2.0
        return int(math.floor((feed_org - cy) / band_w)) if band_w > 0 else 0

    remaining = n - (1 if last >= 0 else 0)
    while remaining > 0:
        # cac duong du dieu kien (khong con duong ben trong chua cat)
        el = [i for i in range(n) if not done[i] and i != last and pending[i] == 0]
        if not el:           # vong long nhau bat thuong -> bo rang buoc
            el = [i for i in range(n) if not done[i] and i != last]
        if mode == 1:        # Reduce Feed: chi xet cac net trong cua so 'feed_win' tinh tu net tien som nhat
            f0 = min(feed_key(i) for i in el)
            el = [i for i in el if feed_key(i) <= f0 + feed_win]
        elif mode == 3:      # Strip Mode: xong het dai nay moi sang dai sau
            b0 = min(snake_key(i) for i in el)
            el = [i for i in el if snake_key(i) == b0]
        bi = -1; bd = None; brev = False
        for i in el:
            p = paths[i]
            if mode == 0:
                bi = i; brev = False; break
            d = (p[0][0] - cur[0]) ** 2 + (p[0][1] - cur[1]) ** 2
            r = False
            if rev_ok and not is_closed(p):
                d1 = (p[-1][0] - cur[0]) ** 2 + (p[-1][1] - cur[1]) ** 2
                if d1 < d:
                    d = d1; r = True
            if bd is None or d < bd:
                bd = d; bi = i; brev = r
        done[bi] = True; rev[bi] = brev; res.append(bi); remaining -= 1
        for pi in kids.get(bi, []):
            pending[pi] -= 1
        p = paths[bi]
        cur = p[0] if brev else p[-1]
    if last >= 0:
        res.append(last)
    return res, rev


def metrics(paths, ord_, rev):
    bb = [bbox(p) for p in paths]
    cur = (min(b[0] for b in bb), max(b[3] for b in bb))
    trav = 0.0; back = 0.0
    prevfeed = None
    for i in ord_:
        p = paths[i]
        s = p[-1] if rev[i] else p[0]
        e = p[0] if rev[i] else p[-1]
        trav += math.hypot(s[0] - cur[0], s[1] - cur[1])
        f = -bb[i][3]
        if prevfeed is not None and f < prevfeed:
            back += prevfeed - f
        prevfeed = f if prevfeed is None else max(prevfeed, f) if False else f
        cur = e
    return trav / 40.0 / 1000.0, back / 40.0 / 1000.0   # (m, m)
