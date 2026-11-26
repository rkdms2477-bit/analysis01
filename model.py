"""산업연관분석 계산 모듈 (브라우저의 Pyodide에서 실행됨).

핵심 아이디어
  1) 한국은행 2023년 기본부문(380부문) 투입산출표를 읽는다.
  2) 분류표(data/classification.csv)로 거래표를 소분류(165)·중분류(83)·대분류(33)로 합산(집계)한다.
  3) 각 분류에서 투입계수(Ad, Am, v)를 다시 구하고 레온티에프 역행렬 L = (I - Ad)^-1 을 계산한다.
  4) 수요충격, 연쇄효과(영향력·감응도), 최종수요 항목별 유발, 분류별 비교 분석을 수행한다.

단위: 금액 = 백만원, 계수 = 무차원(최종수요 1원당 유발되는 금액, 원).
"""
import json, io, csv
import numpy as np
import openpyxl

book = None
FD_CODES = ['9111', '9112', '9121', '9122', '9131', '9132', '9140']
LEVELS = [('basic', '기본부문'), ('small', '소분류'), ('mid', '중분류'), ('large', '대분류')]
KEYCOLS = {'basic': ('기본부문코드', '기본부문명'), 'small': ('소분류코드', '소분류명'),
           'mid': ('중분류코드', '중분류명'), 'large': ('대분류코드', '대분류명')}
TOL_COEF = 1e-8   # 계수 잔차 허용값
TOL_REL = 1e-9    # 금액(상대오차) 허용값


def emit(x):
    return json.dumps(x, ensure_ascii=False, allow_nan=False)


def clean(s):
    return ' '.join(str(s or '').split())


def grid(sheet, rowcodes, colcodes):
    """시트에서 (행코드 x 열코드) 숫자 행렬을 읽는다. 머리글은 5번째 행(인덱스 4)."""
    rows = book[sheet]
    ri = {str(r[0]): i for i, r in enumerate(rows) if r and r[0] is not None}
    ci = {str(c): i for i, c in enumerate(rows[4]) if c is not None}
    a = np.array([[rows[ri[r]][ci[c]] for c in colcodes] for r in rowcodes], dtype=float)
    if not np.isfinite(a).all():
        raise ValueError(sheet + ': 비수치 또는 결측 데이터')
    return a


def initialize(raw, class_text):
    global book, codes, names, sheets, N, X, FD, FD_NAMES, LV, CLS, valid
    wb = openpyxl.load_workbook(io.BytesIO(bytes(raw)), read_only=True, data_only=True)
    book = {s: list(wb[s].values) for s in wb.sheetnames}
    wb.close()
    sheets = list(book)
    base = book['국산투입계수(Ad)']
    codes = [str(c) for c in base[4][2:] if c is not None and str(c).isdigit() and int(str(c)) < 9000]
    if len(codes) != 380 or len(set(codes)) != len(codes):
        raise ValueError('이 버전은 2023년 380부문 기본부문 워크북 구조만 지원합니다.')
    N = len(codes)
    nm = {str(r[0]): str(r[1]) for r in base[6:] if r and r[0] is not None}
    names = [nm[c] for c in codes]

    # ---- 시트에서 읽는 값 ----
    Ad = grid('국산투입계수(Ad)', codes, codes)       # 국산 투입계수
    Am = grid('수입투입계수(Am)', codes, codes)       # 수입 투입계수
    v = grid('총투입계수(A)', ['9690'], codes)[0]     # 부가가치계수(부가가치 / 총산출)
    L0 = grid('생산유발계수', codes, codes)
    M0 = grid('수입유발계수', codes, codes)
    V0 = grid('부가가치유발계수', codes, codes)
    X = grid('A표_총거래표(생산자)', ['9790'], codes)[0]   # 부문별 총산출(= 총투입), 백만원
    FD = grid('A표_국산거래표(생산자)', codes, FD_CODES)    # 국산품 최종수요 (항목 7개), 백만원
    fdrow = book['A표_국산거래표(생산자)']
    ci = {str(c): i for i, c in enumerate(fdrow[4]) if c is not None}
    FD_NAMES = [clean(fdrow[5][ci[c]]) for c in FD_CODES]
    P_sheet = grid('최종수요 항목별 생산유발액', codes, FD_CODES)

    # ---- 분류표 ----
    CLS = {}
    for r in csv.DictReader(io.StringIO(class_text.lstrip('﻿'))):
        CLS[str(r['기본부문코드']).strip()] = {k: str(v_).strip() for k, v_ in r.items()}
    miss = [c for c in codes if c not in CLS]
    if miss:
        raise ValueError('분류표에 없는 기본부문: ' + ', '.join(miss[:5]))

    # ---- 분류 수준별 집계 ----
    LV = {}
    eyeN = np.eye(N)
    for lv, _ in LEVELS:
        kc, kn = KEYCOLS[lv]
        order, idx, label = [], {}, {}
        for c in codes:
            k = CLS[c][kc]
            if k not in idx:
                idx[k] = len(order); order.append(k); label[k] = CLS[c][kn]
        G = len(order)
        S = np.zeros((G, N))
        for j, c in enumerate(codes):
            S[idx[CLS[c][kc]], j] = 1.0
        xg = S @ X
        pos = xg > 0
        den = np.where(pos, xg, 1.0)
        # 거래액 = 계수 x 총산출 → 행·열 방향으로 합산 → 다시 총산출로 나눠 집계 계수를 구함
        Adg = (S @ (Ad * X[None, :]) @ S.T) / den[None, :]
        Amg = (S @ (Am * X[None, :]) @ S.T) / den[None, :]
        vg = (S @ (v * X)) / den
        Lg = np.linalg.inv(np.eye(G) - Adg)
        LV[lv] = dict(G=G, S=S, order=order, index=idx, label=label, x=xg, pos=pos,
                      Ad=Adg, Am=Amg, v=vg, L=Lg, M=Amg @ Lg, V=vg[:, None] * Lg, F=S @ FD,
                      members=[[codes[j] for j in np.where(S[i] > 0)[0]] for i in range(G)])

    # ---- 검증 ----
    res = {}
    b = LV['basic']
    res['기본부문 (I-Ad)·L-I (시트 계수 일관성)'] = float(np.max(np.abs((eyeN - Ad) @ L0 - eyeN)))
    res['기본부문 재계산 L - 시트 생산유발계수'] = float(np.max(np.abs(b['L'] - L0)))
    res['기본부문 재계산 M - 시트 수입유발계수'] = float(np.max(np.abs(b['M'] - M0)))
    res['기본부문 재계산 V - 시트 부가가치유발계수'] = float(np.max(np.abs(b['V'] - V0)))
    res['기본부문 L·최종수요 - 시트 항목별 생산유발액(상대)'] = float(np.max(np.abs(b['L'] @ FD - P_sheet)) / np.max(np.abs(P_sheet)))
    for lv, lname in LEVELS:
        d = LV[lv]; p = d['pos']
        res[lname + ' 투입구조 Ad+Am+v 열합=1'] = float(np.max(np.abs(d['Ad'].sum(0) + d['Am'].sum(0) + d['v'] - 1)[p]))
        res[lname + ' 수입유발+부가가치유발 열합=1'] = float(np.max(np.abs(d['M'].sum(0) + d['V'].sum(0) - 1)[p]))
        res[lname + ' 총산출 보존(상대)'] = float(abs(d['x'].sum() - X.sum()) / X.sum())
        res[lname + ' 산출균형 L·F-x (상대)'] = float(np.max(np.abs(d['L'] @ d['F'].sum(1) - d['x'])) / np.max(d['x']))
    valid = all(val < (TOL_REL if ('상대' in k) else TOL_COEF) for k, val in res.items())
    if not valid:
        raise ValueError('계수 검증 실패: ' + str(res))

    levels = {}
    for lv, lname in LEVELS:
        d = LV[lv]
        levels[lv] = {'name': lname, 'n': d['G'],
                      'sectors': [{'code': k, 'name': d['label'][k], 'members': len(d['members'][i]),
                                   'dead': bool(not d['pos'][i])} for i, k in enumerate(d['order'])]}
    cls_rows = [{'code': c, 'name': n, 'small': CLS[c]['소분류코드'] + ' ' + CLS[c]['소분류명'],
                 'mid': CLS[c]['중분류코드'] + ' ' + CLS[c]['중분류명'],
                 'large': CLS[c]['대분류코드'] + ' ' + CLS[c]['대분류명']} for c, n in zip(codes, names)]
    return emit({'levels': levels, 'classification': cls_rows, 'sheets': sheets,
                 'fdNames': FD_NAMES, 'residuals': res,
                 'deadBasic': [codes[i] for i in range(N) if not b['pos'][i]]})


def explore(sheet, rowcode):
    rows = book[sheet]
    choices = [{'code': str(r[0]), 'name': str(r[1])} for r in rows[6:] if len(r) > 1 and r[0] is not None and r[1] is not None]
    chosen = next((r for r in rows[6:] if str(r[0]) == rowcode), None)
    if chosen is None:
        chosen = next(r for r in rows[6:] if r[0] is not None and r[1] is not None)
    cells = []
    for i in range(2, len(rows[4])):
        if rows[4][i] is None:
            continue
        val = chosen[i] if i < len(chosen) else None
        if isinstance(val, (float, int)):
            val = float(val)
        elif val is not None:
            val = str(val)
        cells.append({'code': str(rows[4][i]), 'name': clean(rows[5][i]), 'value': val})
    unit = str(rows[3][0] or '')
    unit = '단위: 백만원' if '백만원' in unit else '계수·비율(무차원) 또는 구성비(%): 행·열 명칭을 확인하세요'
    return emit({'rows': choices, 'selected': str(chosen[0]), 'name': str(chosen[1]), 'unit': unit, 'cells': cells})


def _shock_vector(d, shocks):
    f = np.zeros(d['G'])
    for s in shocks:
        a = float(s['amount'])
        if not np.isfinite(a) or a < 0:
            raise ValueError('수요 증가액은 유한한 0 이상의 수여야 합니다.')
        i = d['index'][s['code']]
        if not d['pos'][i]:
            raise ValueError(d['label'][s['code']] + ': 국내 생산이 0인 부문(전량 수입)이라 국산품 수요충격을 줄 수 없습니다.')
        f[i] += a
    if not f.sum() > 0:
        raise ValueError('한 산업 이상의 양의 수요 증가액을 입력하세요.')
    return f


def simulate(payload):
    """국산품 최종수요 증가 → 생산·수입·부가가치 유발효과 (직접/간접 분해 포함)."""
    p = json.loads(payload); d = LV[p['level']]
    f = _shock_vector(d, p['shocks'])
    x = d['L'] @ f; m = d['M'] @ f; va = d['V'] @ f
    rows = [{'code': k, 'name': d['label'][k], 'direct': float(f[i]), 'production': float(x[i]),
             'indirect': float(x[i] - f[i]), 'imports': float(m[i]), 'valueAdded': float(va[i])}
            for i, k in enumerate(d['order'])]
    rows.sort(key=lambda r: r['production'], reverse=True)
    tot = float(f.sum())
    return emit({'demand': tot, 'production': float(x.sum()), 'imports': float(m.sum()),
                 'valueAdded': float(va.sum()), 'multiplier': float(x.sum() / tot),
                 'vaRate': float(va.sum() / tot), 'importRate': float(m.sum() / tot), 'rows': rows})


def linkage(level):
    """영향력계수(후방연쇄) · 감응도계수(전방연쇄): 생산유발계수표 열합·행합을 전 산업 평균으로 나눈 값."""
    d = LV[level]; L = d['L']
    cs = L.sum(0); rs = L.sum(1)
    back = cs / cs.mean(); fwd = rs / rs.mean()
    rows = []
    for i, k in enumerate(d['order']):
        b, f_ = float(back[i]), float(fwd[i])
        t = 'key' if (b >= 1 and f_ >= 1) else 'back' if b >= 1 else 'fwd' if f_ >= 1 else 'weak'
        rows.append({'code': k, 'name': d['label'][k], 'colsum': float(cs[i]), 'rowsum': float(rs[i]),
                     'backward': b, 'forward': f_, 'type': t, 'dead': bool(not d['pos'][i])})
    return emit({'rows': rows, 'meanColsum': float(cs.mean()), 'meanRowsum': float(rs.mean())})


def final_demand(level):
    """최종수요 항목(민간소비·정부소비·투자·재고·수출 등)별 생산·수입·부가가치 유발액."""
    d = LV[level]; F = d['F']
    P = d['L'] @ F; Q = d['M'] @ F; R = d['V'] @ F
    items = []
    for k in range(F.shape[1]):
        dem = float(F[:, k].sum())
        items.append({'name': FD_NAMES[k], 'demand': dem, 'production': float(P[:, k].sum()),
                      'imports': float(Q[:, k].sum()), 'valueAdded': float(R[:, k].sum()),
                      'coef': float(P[:, k].sum() / dem) if dem else None})
    sectors = [{'code': k, 'name': d['label'][k], 'production': P[i].tolist(), 'imports': Q[i].tolist(),
                'valueAdded': R[i].tolist(), 'demand': F[i].tolist()} for i, k in enumerate(d['order'])]
    return emit({'items': items, 'sectors': sectors})


def compare(payload):
    """같은 기본부문 충격을 4개 분류(기본·소·중·대)로 계산해 결과를 비교한다."""
    shocks = json.loads(payload)
    out = []
    for lv, lname in LEVELS:
        d = LV[lv]; f = np.zeros(d['G']); tot = 0.0
        for s in shocks:
            a = float(s['amount'])
            if not np.isfinite(a) or a <= 0:
                raise ValueError('양의 증가액을 입력하세요.')
            j = codes.index(s['code'])
            if not LV['basic']['pos'][j]:
                raise ValueError(names[j] + ': 국내 생산이 0인 부문(전량 수입)입니다.')
            f += d['S'][:, j] * a; tot += a
        x = d['L'] @ f; m = d['M'] @ f; va = d['V'] @ f
        grp = [d['label'][d['order'][int(i)]] for i in np.where(f > 0)[0]]
        out.append({'level': lv, 'name': lname, 'n': d['G'], 'group': ' · '.join(grp), 'demand': tot,
                    'production': float(x.sum()), 'imports': float(m.sum()), 'valueAdded': float(va.sum()),
                    'multiplier': float(x.sum() / tot)})
    return emit({'rows': out})
