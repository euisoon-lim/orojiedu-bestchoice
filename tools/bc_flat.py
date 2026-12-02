# -*- coding: utf-8 -*-
"""
bc_flat.py — '평탄화된' PPTX(표·그룹이 도형/텍스트박스로 풀린 파일) 복원기
  - flat_table(flat, prs)   : 도형 좌표로 표 격자 복원 → {'cols', 'rows'} (bc_convert.table_to_grid 와 동일 포맷)
  - flat_overview(flat, prs): 개요 슬라이드에서 (카테고리명, 상품 3줄) 쌍 복원
  - flat_reason(flat, prs)  : 선정이유 슬라이드에서 라벨(상품 특징/선정 이유/세일즈 포인트)별 내용 복원
좌표는 슬라이드 폭/높이 대비 %(0~100) 로 정규화해서 다룬다.
"""
import re
from pptx.enum.shapes import MSO_SHAPE_TYPE

LABELS = {'상품특징': 'feature', '선정이유': 'reason', '세일즈포인트': 'sales'}
DASH = r'[–\-—]'

def _norm(s): return re.sub(r'[\s/／·ㆍ,\.\n]+', '', s or '')
def _txt(s):
    if not getattr(s, 'has_text_frame', False) or not s.has_text_frame: return ''
    return '\n'.join(p.text.strip() for p in s.text_frame.paragraphs if p.text.strip())
def _paras(s):
    if not getattr(s, 'has_text_frame', False) or not s.has_text_frame: return []
    return [p.text.strip() for p in s.text_frame.paragraphs if p.text.strip()]

def _box(s, W, H):
    return (s.left / W * 100, s.top / H * 100, (s.left + s.width) / W * 100, (s.top + s.height) / H * 100)

def _cluster(vals, tol):
    vals = sorted(vals); out = []
    for v in vals:
        if out and v - out[-1][-1] <= tol: out[-1].append(v)
        else: out.append([v])
    return [sum(c) / len(c) for c in out]

def _near(bounds, v, tol):
    best = min(range(len(bounds)), key=lambda i: abs(bounds[i] - v))
    return best if abs(bounds[best] - v) <= tol else None

# ─────────────────────────────────────────────────────────────────────────────
def flat_table(flat, prs, y_min=12.0, y_max=91.0, tol=0.9):
    """도형 좌표로 표 복원. 표 영역(컨테이너) 안의 사각형/텍스트박스 모서리로 행·열 경계를 만든다."""
    W, H = prs.slide_width, prs.slide_height
    items = []
    for s in flat:
        if s.shape_type == MSO_SHAPE_TYPE.PICTURE: continue
        x0, y0, x1, y1 = _box(s, W, H)
        if y0 < y_min or y1 > y_max + 1: continue
        items.append((s, x0, y0, x1, y1, _txt(s)))
    if not items: return None
    # 컨테이너(가장 큰 빈 사각형) → 표 영역
    big = [it for it in items if (it[3] - it[1]) > 60 and (it[4] - it[2]) > 30 and not it[5]]
    if big:
        cont = max(big, key=lambda it: (it[3] - it[1]) * (it[4] - it[2]))
        rx0, ry0, rx1, ry1 = cont[1] - tol, cont[2] - tol, cont[3] + tol, cont[4] + tol
        items = [it for it in items if it is not cont and it[1] >= rx0 and it[2] >= ry0 and it[3] <= rx1 and it[4] <= ry1]
    else:
        # 컨테이너가 없으면 텍스트가 있는 셀 박스들의 외곽을 표 영역으로
        cells0 = [it for it in items if it[5] and (it[3] - it[1]) >= 2 and (it[4] - it[2]) >= 2]
        if len(cells0) < 6: return None
        rx0 = min(it[1] for it in cells0) - tol; rx1 = max(it[3] for it in cells0) + tol
        ry0 = min(it[2] for it in cells0) - tol; ry1 = max(it[4] for it in cells0) + tol
        items = [it for it in items if it[1] >= rx0 and it[2] >= ry0 and it[3] <= rx1 and it[4] <= ry1]
    # 셀 후보: 선(두께<1%)이 아닌 사각형/텍스트박스
    cells = [it for it in items if (it[3] - it[1]) >= 1.5 and (it[4] - it[2]) >= 1.5]
    if len(cells) < 6: return None
    # 경계: 셀 후보들의 좌/우, 상/하 모서리 군집 — 2개 이상 셀이 공유하는 값만 경계로 인정
    def bounds(vals):
        cl = _cluster(vals, tol)
        cnt = [sum(1 for v in vals if abs(v - c) <= tol) for c in cl]
        return [c for c, n in zip(cl, cnt) if n >= 2]
    # 경계 기준 도형: 배경 사각형(텍스트 없음)이 충분하면 그것만 사용 — 셀 안 보조 텍스트가 경계를 오염시키지 않도록
    bg = [it for it in cells if not it[5]]
    src = bg if len(bg) >= 6 else cells
    xb = bounds([it[1] for it in src] + [it[3] for it in src])
    yb = bounds([it[2] for it in src] + [it[4] for it in src])
    if len(xb) < 3 or len(yb) < 3: return None
    ncol, nrow = len(xb) - 1, len(yb) - 1
    grid = {}      # (r0,c0,r1,c1) -> [texts]
    floating = []  # 경계에 맞지 않는 작은 텍스트(셀 안의 보조 텍스트)
    for it in cells:
        s, x0, y0, x1, y1, t = it
        c0, c1, r0, r1 = _near(xb, x0, tol), _near(xb, x1, tol), _near(yb, y0, tol), _near(yb, y1, tol)
        if None in (c0, c1, r0, r1) or c1 <= c0 or r1 <= r0:
            if t: floating.append(it)
            continue
        key = (r0, c0, r1, c1)
        grid.setdefault(key, [])
        if t: grid[key].append((y0, x0, t))
    # 겹치는 범위 정리: 같은 (r0,c0) 에 여러 span 이 있으면 텍스트가 있는/큰 것을 우선
    by_start = {}
    for key, ts in grid.items():
        r0, c0, r1, c1 = key
        cur = by_start.get((r0, c0))
        score = (1 if ts else 0, (r1 - r0) * (c1 - c0))
        if cur is None or score > cur[0]: by_start[(r0, c0)] = (score, key, ts)
    # 셀 안의 보조 텍스트를 중심점 기준으로 소속 셀에 합치기
    def find_cell(cx, cy):
        for (r0, c0), (_, key, ts) in by_start.items():
            _, _, r1, c1 = key
            if xb[c0] - tol <= cx <= xb[c1] + tol and yb[r0] - tol <= cy <= yb[r1] + tol: return (r0, c0)
        return None
    for s, x0, y0, x1, y1, t in floating:
        k = find_cell((x0 + x1) / 2, (y0 + y1) / 2)
        if k: by_start[k][2].append((y0, x0, t))
    # 점유 맵 → 빈 칸 채우기 → rows 생성
    occ = [[False] * ncol for _ in range(nrow)]
    rows = [[] for _ in range(nrow)]
    for (r0, c0), (_, key, ts) in sorted(by_start.items()):
        _, _, r1, c1 = key
        if any(occ[r][c] for r in range(r0, r1) for c in range(c0, c1)):
            continue   # 이미 점유된 영역과 겹치면 무시(배경 사각형 중복 등)
        for r in range(r0, r1):
            for c in range(c0, c1): occ[r][c] = True
        text = '\n'.join(t for _, _, t in sorted(ts))
        d = {'t': text, 'c': c0}
        if r1 - r0 > 1: d['h'] = r1 - r0
        if c1 - c0 > 1: d['w'] = c1 - c0
        rows[r0].append(d)
    for r in range(nrow):
        for c in range(ncol):
            if not occ[r][c]:
                rows[r].append({'t': '', 'c': c}); occ[r][c] = True
        rows[r].sort(key=lambda d: d['c'])
    # 모든 셀이 비어 있는 행 제거(장식용 띠 등)
    keep = [i for i, r in enumerate(rows) if any(d['t'] for d in r)]
    if len(keep) < len(rows):
        rows = [rows[i] for i in keep]   # 행 삭제 시 rowspan 이 어긋날 수 있으나, 빈 행은 통상 표 바깥 장식
    return {'cols': ncol, 'rows': rows, 'bounds': (xb[0], yb[0], xb[-1], yb[-1])}

# ─────────────────────────────────────────────────────────────────────────────
def flat_overview(flat, prs, tol=1.0):
    """개요 슬라이드: 좁은 사각형(카테고리) + 같은 높이의 넓은 사각형(상품 3줄) 쌍을 찾는다."""
    W, H = prs.slide_width, prs.slide_height
    rects, texts = [], []
    for s in flat:
        if s.shape_type == MSO_SHAPE_TYPE.PICTURE: continue
        x0, y0, x1, y1 = _box(s, W, H); t = _txt(s)
        if y0 < 11 or y0 > 92: continue
        if t: texts.append((x0, y0, x1, y1, t, s))
        # 배경 사각형뿐 아니라 텍스트가 든 박스 자체도 칸 후보(박스에 바로 글이 들어간 양식)
        if (x1 - x0) >= 6 and (y1 - y0) >= 6: rects.append((x0, y0, x1, y1))
    narrow = [r for r in rects if 6 <= (r[2] - r[0]) <= 22 and (r[3] - r[1]) <= 25]
    out = []
    for n in sorted(narrow, key=lambda r: r[1]):
        wide = [r for r in rects if (r[2] - r[0]) > 35 and abs(r[1] - n[1]) <= tol and r[0] >= n[2] - tol]
        if not wide: continue
        w = min(wide, key=lambda r: r[0])
        def inside(tb, r):
            cx, cy = (tb[0] + tb[2]) / 2, (tb[1] + tb[3]) / 2
            return r[0] - tol <= cx <= r[2] + tol and r[1] - tol <= cy <= r[3] + tol
        cat = ' '.join(tb[4].replace('\n', ' ') for tb in sorted(texts, key=lambda tb: (tb[1], tb[0])) if inside(tb, n))
        prods = []
        for tb in sorted(texts, key=lambda tb: tb[1]):
            if inside(tb, w):
                for line in _paras(tb[5]):
                    if re.search(DASH, line): prods.append(re.sub(r'\s+', ' ', line).strip())
        cat = re.sub(r'\s*/\s*', '/', cat).strip()
        if cat and prods and not any(o[0] == cat for o in out): out.append((cat, prods))
    return out

# ─────────────────────────────────────────────────────────────────────────────
def flat_reason(flat, prs):
    """선정이유 슬라이드: 왼쪽 라벨(상품 특징/선정 이유/세일즈 포인트) ↔ 오른쪽 내용 박스를 세로 위치로 매칭."""
    W, H = prs.slide_width, prs.slide_height
    lab, body = [], []
    for s in flat:
        t = _txt(s)
        if not t: continue
        x0, y0, x1, y1 = _box(s, W, H)
        if y0 < 11 or y0 > 92: continue
        if x0 < 20: lab.append([y0, y1, t])
        else: body.append((y0, y1, s))
    # 라벨 조각 합치기(세일즈/포인트 처럼 두 박스로 나뉜 경우)
    lab.sort(); merged = []
    for y0, y1, t in lab:
        # 바로 위 조각이 아직 완전한 라벨이 아니고(세일즈 → 세일즈포인트), 합친 결과가 라벨 앞부분과 맞을 때만 병합
        if merged and y0 - merged[-1][1] <= 2.5 and _norm(merged[-1][2]) not in LABELS \
           and any(k.startswith(_norm(merged[-1][2] + t)) for k in LABELS):
            merged[-1][1] = y1; merged[-1][2] += t
        else: merged.append([y0, y1, t])
    labels = [((y0 + y1) / 2, LABELS[_norm(t)]) for y0, y1, t in merged if _norm(t) in LABELS]
    if not labels: return {}
    detail = {}
    for y0, y1, s in sorted(body, key=lambda b: b[0]):
        cy = (y0 + y1) / 2
        key = min(labels, key=lambda l: abs(l[0] - cy))[1]
        detail.setdefault(key, []).extend(re.sub(r'\s+', ' ', p) for p in _paras(s))
    return detail

# ─────────────────────────────────────────────────────────────────────────────
# 2026-12: 격자선이 배경 그림에 있고 글자 상자만 떠 있는 '텍스트 전용' 평탄화 대응
def _text_items(flat, prs, y_min=10.0, y_max=92.0):
    W, H = prs.slide_width, prs.slide_height
    out = []
    for s in flat:
        if s.shape_type == MSO_SHAPE_TYPE.PICTURE: continue
        t = _txt(s)
        if not t: continue
        x0, y0, x1, y1 = _box(s, W, H)
        if y0 < y_min or y0 > y_max: continue
        if re.fullmatch(r'\d{1,2}', t): continue           # 페이지 번호
        out.append({'x0': x0, 'y0': y0, 'x1': x1, 'y1': y1, 'cx': (x0 + x1) / 2, 'cy': (y0 + y1) / 2, 't': t})
    return out

def _rows_by_gap(items, gap=1.5):
    """세로 간격으로 논리 행 묶기: 위 행의 바닥과 1.5% 이상 떨어지면 새 행"""
    rows = []
    for it in sorted(items, key=lambda i: i['y0']):
        if rows and it['y0'] - rows[-1]['bottom'] <= gap:
            rows[-1]['items'].append(it); rows[-1]['bottom'] = max(rows[-1]['bottom'], it['y1'])
        else:
            rows.append({'items': [it], 'bottom': it['y1']})
    return [r['items'] for r in rows]

def _gap_clusters(vals, gap):
    vals=sorted(vals); out=[]
    for v in vals:
        if out and v-out[-1][-1] <= gap: out[-1].append(v)
        else: out.append([v])
    return out

def _merge_stack(boxes, gap=0.7):
    """같은 열에서 세로로 바로 붙은 라벨 줄(예: 재가/시설 + (1-5등급)) 합치기"""
    out = []
    for b in sorted(boxes, key=lambda b: b['y0']):
        m = next((g for g in out if 0 <= b['y0'] - g['y1'] <= gap and min(b['x1'], g['x1']) - max(b['x0'], g['x0']) > 0), None)
        if m: m['y1'] = b['y1']; m['t'] += '\n' + b['t']; m['x0'] = min(m['x0'], b['x0']); m['x1'] = max(m['x1'], b['x1'])
        else: out.append(dict(b))
    for g in out: g['cy'] = (g['y0'] + g['y1']) / 2; g['cx'] = (g['x0'] + g['x1']) / 2
    return out

def _real_cols(boxes, gap=3.0, min_n=2):
    """중심 x 군집 중, 같은 행(cy 차 1.2 이내)에 다른 군집 상자와 함께 나오는 군집만 '실제 열'로 인정"""
    cl = [c for c in _gap_clusters([b['cx'] for b in boxes], gap) if len(c) >= min_n]
    cents = [sum(c) / len(c) for c in cl]
    if len(cents) <= 1: return cents
    def k_of(b): return min(range(len(cents)), key=lambda k: abs(cents[k] - b['cx']))
    real = set()
    for a in boxes:
        for b in boxes:
            if a is not b and abs(a['cy'] - b['cy']) < 1.2:
                ka, kb = k_of(a), k_of(b)
                if ka != kb and abs(cents[ka] - a['cx']) < 2.5 and abs(cents[kb] - b['cx']) < 2.5: real.update((ka, kb))
    return [c for k, c in enumerate(cents) if k in real] or [sum(cents) / len(cents)]

def flat_table_text(flat, prs, title='', _force_lcols=None):
    """글자 상자만 있는 표(격자선은 배경 그림) 복원.
    행 = 라벨 앵커(안쪽 라벨열 상자 / 열 전체에 걸친 라벨), 바깥 라벨은 앵커 묶음에 rowspan(DP 분할),
    열 = 라벨 실제 열 + 보험사별 실제 보조열(같은 행에 함께 나오는 군집만)."""
    items = [i for i in _text_items(flat, prs) if i['t'] != title and i['y0'] > 8]
    if len(items) < 8: return None
    g0 = next((i for i in items if _norm(i['t']) == '구분'), None)
    if g0 is None: return None
    hdr = sorted([i for i in items if abs(i['y0'] - g0['y0']) <= 1.0], key=lambda i: i['x0'])
    ins = [i for i in hdr if i is not g0 and i['x0'] > g0['x1']]
    if len(ins) < 2: return None
    top = min(i['y0'] for i in hdr)
    body = [i for i in items if i['y0'] > top + 0.5 and i not in hdr]
    centers = [g0['cx']] + [i['cx'] for i in ins]
    bnd = [(centers[k] + centers[k + 1]) / 2 for k in range(len(centers) - 1)] + [101.0]
    lab_end = bnd[0]
    labs = _merge_stack([b for b in body if b['cx'] < lab_end])
    vals = [b for b in body if b['cx'] >= lab_end]
    lcols = _force_lcols or (_real_cols(labs) if labs else [g0['cx']])
    L = len(lcols)
    def lab_col(b):
        k = min(range(L), key=lambda k: abs(lcols[k] - b['cx']))
        return k if (L == 1 or abs(lcols[k] - b['cx']) < 2.5) else None   # None = 라벨열 전체에 걸침
    # 보험사별 보조열
    vcols = []   # (center, ins_idx)
    for k in range(len(ins)):
        bx = [b for b in vals if bnd[k] <= b['cx'] < bnd[k + 1]]
        cs = _real_cols(bx, gap=3.0, min_n=3) if bx else []
        if len(cs) < 2: cs = [ins[k]['cx']]
        vcols += [(c, k) for c in cs]
    ncol = L + len(vcols)
    def val_span(b):
        k = next(kk for kk in range(len(ins)) if bnd[kk] <= b['cx'] < bnd[kk + 1])
        sub = [L + j for j, (c, ii) in enumerate(vcols) if ii == k]
        if len(sub) == 1: return sub[0], sub[0]
        near = min(sub, key=lambda j: abs(vcols[j - L][0] - b['cx']))
        return (near, near) if abs(vcols[near - L][0] - b['cx']) < 2.5 else (sub[0], sub[-1])
    # 앵커(행): 안쪽 라벨열 상자 + 걸침 라벨. 바깥 라벨은 따로
    inner = L - 1
    anchors, outers = [], []
    for g in labs:
        c = lab_col(g)
        if c is None: anchors.append({'cy': g['cy'], 'y0': g['y0'], 'y1': g['y1'], 'lab': g, 'span': True})
        elif c == inner: anchors.append({'cy': g['cy'], 'y0': g['y0'], 'y1': g['y1'], 'lab': g, 'span': False})
        else: outers.append((c, g))
    # 값 행 중 어느 앵커와도 멀고(>2.0) 보험사 전부를 덮는 줄 → 라벨 없는 행(고아 행)
    def full_line(cy):
        line = [b for b in vals if abs(b['cy'] - cy) <= 0.8]
        return len({next(kk for kk in range(len(ins)) if bnd[kk] <= b['cx'] < bnd[kk + 1]) for b in line}) >= len(ins)
    seen = set()
    for b in sorted(vals, key=lambda b: b['cy']):
        d = min((abs(a['cy'] - b['cy']) for a in anchors), default=99)
        key = round(b['cy'] * 2) / 2
        if d > 2.0 and full_line(b['cy']) and not any(abs(key - s) <= 0.8 for s in seen):
            seen.add(key); anchors.append({'cy': b['cy'], 'y0': b['y0'], 'y1': b['y1'], 'lab': None, 'span': False})
    anchors.sort(key=lambda a: a['cy'])
    if not anchors: return None
    # 값 상자 → 가장 가까운 앵커
    for a in anchors: a['cells'] = {}
    for b in sorted(vals, key=lambda b: (b['y0'], b['x0'])):
        a = min(anchors, key=lambda a: abs(a['cy'] - b['cy']))
        c0, c1 = val_span(b)
        k = next((kk for kk in a['cells'] if kk[0] <= c0 and c1 <= kk[1]), None) or (c0, c1)
        a['cells'].setdefault(k, []).append(b['t'])
    # 빈 걸침 라벨 앵커(예: 상품명)는 인접 고아 행들에 rowspan 으로 붙임
    rows_lab = {}   # anchor idx -> (text, span_cols, rowspan)
    for i, a in enumerate(anchors):
        if a['lab'] is not None: rows_lab[i] = [a['lab']['t'], a['span'], 1]
    for i, a in enumerate(anchors):
        if a['lab'] is not None and a['span'] and not a['cells']:
            near = [j for j, b in enumerate(anchors) if b['lab'] is None and abs(b['cy'] - a['cy']) <= 3.0]
            if near:
                j0, j1 = min(near), max(near)
                rows_lab.pop(i); rows_lab[j0] = [a['lab']['t'], True, sum(1 for q in range(j0, j1 + 1) if q != i)]
                a['drop'] = True
    keep = [i for i, a in enumerate(anchors) if not a.get('drop')]
    remap = {old: new for new, old in enumerate(keep)}
    anchors = [anchors[i] for i in keep]
    rows_lab = {remap[i]: v for i, v in rows_lab.items() if i in remap}
    # 바깥 라벨 → 안쪽 앵커 묶음(DP: 묶음 중심과 라벨 중심 차 최소, 걸침 앵커는 경계)
    outer_span = {}   # (row, col) -> rowspan
    if L > 1 and outers:
        for c in range(L - 1):
            labs_c = sorted([g for cc, g in outers if cc == c], key=lambda g: g['cy'])
            segs, cur = [], []
            for i, a in enumerate(anchors):
                if a['span'] or a['lab'] is None: (segs.append(cur) if cur else None); cur = []
                else: cur.append(i)
            if cur: segs.append(cur)
            for seg in segs:
                ls = [g for g in labs_c if anchors[seg[0]]['y0'] - 3 <= g['cy'] <= anchors[seg[-1]]['y1'] + 3]
                if not ls: continue
                n, m = len(seg), len(ls)
                INF = 1e9
                # dp[j][i]: 앞의 j 라벨이 앵커 0..i-1 을 차지(앞쪽 앵커는 라벨 없이 건너뛸 수 없음 → 첫 라벨이 0부터)
                import functools
                @functools.lru_cache(None)
                def f(j, i):
                    if j == m: return (0, ()) if i == n else (INF, ())
                    best = (INF, ())
                    for e in range(i + 1, n - (m - j - 1) + 1):
                        cys = [anchors[seg[q]]['cy'] for q in range(i, e)]
                        cost = abs(sum(cys) / len(cys) - ls[j]['cy'])
                        sub = f(j + 1, e)
                        if cost + sub[0] < best[0]: best = (cost + sub[0], ((i, e),) + sub[1])
                    return best
                res = f(0, 0)[1]
                for (i0, i1), g in zip(res, ls):
                    outer_span[(seg[i0], c)] = (g['t'], i1 - i0)
                    for q in range(i0 + 1, i1): outer_span[(seg[q], c)] = None
    # 라벨열이 하나로 잡혔는데 '값이 하나도 없는 라벨 행'이 있고 그 라벨이 다른 라벨보다 왼쪽(2.5%↑)이면 → 바깥 라벨열로 재해석
    if L == 1 and _force_lcols is None:
        empt = [a for a in anchors if a['lab'] is not None and not a['span'] and not a['cells']]
        others = [a['lab']['cx'] for a in anchors if a['lab'] is not None and a['cells']]
        if empt and others:
            med = sorted(others)[len(others) // 2]
            outer = [a for a in empt if med - a['lab']['cx'] > 2.5]
            if outer:
                # 안쪽 열 = 바깥 라벨 높이 범위(±3%) 안에 있는 값 있는 라벨들의 중심
                nb = [a['lab']['cx'] for e in outer for a in anchors
                      if a['lab'] is not None and a['cells'] and e['y0'] - 3 <= a['cy'] <= e['y1'] + 3]
                inner_cx = sorted(nb)[len(nb) // 2] if nb else med
                return flat_table_text(flat, prs, title, _force_lcols=[sum(a['lab']['cx'] for a in outer) / len(outer), inner_cx])
    # 행 조립
    rows = [[{'t': g0['t'], 'c': 0, **({'w': L} if L > 1 else {})}] +
            [dict({'t': i['t'], 'c': min(L + j for j, (_, ii) in enumerate(vcols) if ii == k)},
                  **({'w': sum(1 for _, ii in vcols if ii == k)} if sum(1 for _, ii in vcols if ii == k) > 1 else {}))
             for k, i in enumerate(ins)]]
    occ = set()
    for r, a in enumerate(anchors):
        out = []
        for c in range(L - 1):
            v = outer_span.get((r, c), 'empty')
            if v is None: continue
            if v == 'empty':
                if (r, c) not in occ: out.append({'t': '', 'c': c})
                continue
            text, h = v
            d = {'t': text, 'c': c}
            if h > 1: d['h'] = h
            out.append(d)
        lab = rows_lab.get(r)
        if lab and (r, L - 1) not in occ:
            text, span, h = lab
            c0 = 0 if (span and L > 1) else L - 1
            out = [d for d in out if d['c'] < c0]
            d = {'t': text, 'c': c0}
            if L - 1 - c0 > 0: d['w'] = L - c0
            if h > 1:
                d['h'] = h
                for q in range(r + 1, r + h):
                    for c in range(c0, L): occ.add((q, c))
            out.append(d)
        elif (r, L - 1) not in occ:
            out.append({'t': '', 'c': L - 1})
        out = [d for d in out if (r, d['c']) not in occ or d['c'] < L - 1 and outer_span.get((r, d['c'])) not in (None,)]
        taken = set()
        for (c0, c1), ts in sorted(a['cells'].items()):
            if any(c in taken for c in range(c0, c1 + 1)): continue
            taken.update(range(c0, c1 + 1))
            d = {'t': '\n'.join(ts), 'c': c0}
            if c1 > c0: d['w'] = c1 - c0 + 1
            out.append(d)
        for c in range(L, ncol):
            if c not in taken: out.append({'t': '', 'c': c})
        rows.append(sorted(out, key=lambda d: d['c']))
    x0 = min(i['x0'] for i in body + hdr); x1 = max(i['x1'] for i in body + hdr); y1 = max(i['y1'] for i in body)
    return {'cols': ncol, 'rows': rows, 'bounds': (x0, top, x1, y1)}

def flat_overview_lines(flat, prs):
    """개요 슬라이드(글자 상자만 있는 양식): '보험사 – 상품명' 줄을 세로 묶음으로 모으고, 묶음 높이 안에 있는 짧은 글자를 카테고리명으로."""
    items = _text_items(flat, prs)
    if not items: return []
    # 같은 줄(top 차 0.8% 이내) 묶고, x 간격 8% 이상이면 별도 조각으로
    lines = []
    for it in sorted(items, key=lambda i: (i['y0'], i['x0'])):
        if lines and abs(it['y0'] - lines[-1][0]['y0']) <= 0.8: lines[-1].append(it)
        else: lines.append([it])
    segs = []   # (x0, y0, y1, text)
    for ln in lines:
        ln.sort(key=lambda i: i['x0']); cur = [ln[0]]
        for it in ln[1:]:
            if it['x0'] - cur[-1]['x1'] > 4: segs.append(cur); cur = [it]
            else: cur.append(it)
        segs.append(cur)
    prods, labels = [], []
    for sg in segs:
        text = ' '.join(i['t'] for i in sg).strip()
        m = re.match(r'^(\S{2,14})\s*' + DASH + r'\s*(.{2,})$', text)
        if m: prods.append({'x': sg[0]['x0'], 'y0': sg[0]['y0'], 'y1': max(i['y1'] for i in sg), 'ins': m.group(1), 'name': m.group(2).strip()})
        elif len(text) <= 14 and not re.search(r'BEST|CHOICE|보험사|자료', text, re.I) and text not in ('생명보험', '손해보험', '제3보험'):
            labels.append({'x': sg[0]['x0'], 'y0': sg[0]['y0'], 'y1': max(i['y1'] for i in sg), 't': text})
    if not prods: return []
    px = min(p['x'] for p in prods)
    labels = [l for l in labels if l['x'] < px - 2]     # 상품 열보다 왼쪽에 있는 글자만 카테고리 후보
    # 상품 줄을 세로 간격 6% 이상으로 묶음
    groups = []
    for p in sorted(prods, key=lambda p: p['y0']):
        if groups and p['y0'] - groups[-1][-1]['y1'] <= 6: groups[-1].append(p)
        else: groups.append([p])
    out = []
    for g in groups:
        if max(p['x'] for p in g) - min(p['x'] for p in g) > 20: continue   # 2단 배치(가성비 상품 등)는 제외
        gy0, gy1 = g[0]['y0'], g[-1]['y1']
        cand = [l for l in labels if gy0 - 3 <= (l['y0'] + l['y1']) / 2 <= gy1 + 3]
        if not cand: continue    # 라벨 없는 묶음(가성비 상품 등)은 제외
        cat = re.sub(r'\s*/\s*', '/', ' '.join(l['t'] for l in sorted(cand, key=lambda l: l['y0']))).strip()
        out.append((cat, [f"{p['ins']} – {p['name']}" for p in g]))
    return out
