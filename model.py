# -*- coding: utf-8 -*-
"""산업연관분석 계산 모듈 (브라우저의 Pyodide에서 실행)

한국은행 2023년 산업연관표(연장표, 생산자가격) Excel 4종을 읽어
- 원자료 탐색, 산업구조 지표, 연쇄효과(영향력·감응도),
- 최종수요 파급효과 시뮬레이션, 가격 파급효과 분석을 수행한다.

기호
  Ad : 국산투입계수 행렬, Am : 수입투입계수 행렬
  L  : 생산유발계수 = (I - Ad)^-1
  M  : 수입유발계수 = Am L
  V  : 부가가치유발계수 = diag(v) L   (v = 부가가치율)
"""
import io
import json

import numpy as np
import openpyxl

LEVEL_NAMES = {
    'large': '통합대분류',
    'mid': '통합중분류',
    'small': '통합소분류',
    'basic': '기본부문',
}

SHEETS = {
    'total': 'A표_총거래표(생산자)',
    'imp': 'A표_수입거래표(생산자)',
    'dom': 'A표_국산거래표(생산자)',
    'A': '총투입계수(A)',
    'Am': '수입투입계수(Am)',
    'Ad': '국산투입계수(Ad)',
    'L': '생산유발계수',
    'M': '수입유발계수',
    'V': '부가가치유발계수',
    'fx': '최종수요 항목별 생산유발액',
    'fm': '최종수요 항목별 수입유발액',
    'fv': '최종수요 항목별 부가가치유발액',
}

FINAL_DEMAND = ['9111', '9112', '9121', '9122', '9131', '9132', '9140']

DATA = {}  # level -> dict


def emit(x):
    return json.dumps(x, ensure_ascii=False, allow_nan=False)


def clean(v):
    if v is None:
        return None
    if isinstance(v, (int, float)):
        f = float(v)
        return f if np.isfinite(f) else None
    return str(v).strip()


def code_of(v):
    return '' if v is None else str(v).strip()


def is_sector(code):
    """9로 시작하는 4자리 코드는 합계·최종수요·부가가치 항목, 나머지는 산업(상품) 부문."""
    return bool(code) and not (len(code) == 4 and code.startswith('9'))


def label(v):
    return '' if v is None else ' '.join(str(v).split())


def sheet_unit(sheet, rowcode=''):
    if rowcode == '9812':
        return '구성비: % (최종수요 항목 합계 = 100)'
    if rowcode == '9811':
        return '유발계수: 최종수요 1원당 유발액(원), 무단위'
    if rowcode == '9801':
        return '영향력계수: 전 산업 평균 = 1인 상대지수'
    if sheet in (SHEETS['total'], SHEETS['imp'], SHEETS['dom'], SHEETS['fx'], SHEETS['fm'], SHEETS['fv']):
        return '단위: 백만원 (2023년 경상가격, 생산자가격 기준)'
    if sheet in (SHEETS['A'], SHEETS['Am'], SHEETS['Ad']):
        return '단위: 무단위 계수 (열 산업 산출액 1원당 투입액, 원/원)'
    if sheet == SHEETS['L']:
        return '단위: 무단위 계수 (열 산업 최종수요 1원당 행 산업 생산유발액, 원/원). 감응도계수 열은 평균 = 1인 상대지수'
    return '단위: 무단위 계수 (열 산업 최종수요 1원당 유발액, 원/원)'


class Table:
    """시트 하나: 행코드·열코드로 값을 찾는다. (5행 = 열코드, 6행 = 열이름, 7행부터 자료)"""

    def __init__(self, title, rows):
        self.title = title
        self.rows = rows
        head = rows[4] if len(rows) > 4 else ()
        names = rows[5] if len(rows) > 5 else ()
        self.cols = []
        self.ci = {}
        for i in range(2, len(head)):
            c = code_of(head[i])
            if not c:
                continue
            self.cols.append((c, label(names[i] if i < len(names) else '')))
            self.ci.setdefault(c, i)
        self.rlist = []
        self.ri = {}
        for i in range(6, len(rows)):
            r = rows[i]
            if not r or r[0] is None:
                continue
            c = code_of(r[0])
            self.rlist.append((c, label(r[1] if len(r) > 1 else '')))
            self.ri.setdefault(c, i)

    def get(self, rcode, ccode):
        i = self.ri.get(rcode)
        j = self.ci.get(ccode)
        if i is None or j is None:
            return None
        r = self.rows[i]
        v = r[j] if j < len(r) else None
        return float(v) if isinstance(v, (int, float)) else None

    def num(self, rcode, ccode):
        v = self.get(rcode, ccode)
        return 0.0 if v is None else v

    def matrix(self, rcodes, ccodes):
        a = np.zeros((len(rcodes), len(ccodes)))
        for i, rc in enumerate(rcodes):
            ri = self.ri.get(rc)
            if ri is None:
                continue
            r = self.rows[ri]
            for j, cc in enumerate(ccodes):
                cj = self.ci.get(cc)
                if cj is not None and cj < len(r) and isinstance(r[cj], (int, float)):
                    a[i, j] = float(r[cj])
        return a

    def vector_row(self, rcode, ccodes):
        return self.matrix([rcode], ccodes)[0]

    def vector_col(self, rcodes, ccode):
        return self.matrix(rcodes, [ccode])[:, 0]


def load(level, raw):
    if level not in LEVEL_NAMES:
        raise ValueError('알 수 없는 분류: ' + str(level))
    if hasattr(raw, 'to_py'):  # 브라우저에서 넘어온 Uint8Array(JsProxy)
        raw = raw.to_py()
    wb = openpyxl.load_workbook(io.BytesIO(bytes(raw)), read_only=True, data_only=True)
    missing = [s for s in SHEETS.values() if s not in wb.sheetnames]
    if missing:
        wb.close()
        raise ValueError('필요한 시트가 없습니다: ' + ', '.join(missing))
    tables = {s: Table(s, list(wb[s].values)) for s in wb.sheetnames}
    order = list(wb.sheetnames)
    wb.close()

    t = {k: tables[v] for k, v in SHEETS.items()}
    codes = [c for c, _ in t['Ad'].cols if is_sector(c)]
    if len(codes) < 2 or len(set(codes)) != len(codes):
        raise ValueError('국산투입계수표에서 산업 코드를 찾지 못했습니다.')
    name_map = dict(t['Ad'].rlist)
    names = [name_map.get(c, c) for c in codes]
    n = len(codes)

    Ad = t['Ad'].matrix(codes, codes)
    Am = t['Am'].matrix(codes, codes)
    L = t['L'].matrix(codes, codes)
    M = t['M'].matrix(codes, codes)
    V = t['V'].matrix(codes, codes)
    v = t['A'].vector_row('9690', codes)  # 부가가치율
    for nm, a in (('국산투입계수', Ad), ('수입투입계수', Am), ('생산유발계수', L)):
        if not np.isfinite(a).all():
            raise ValueError(nm + ': 비수치 자료가 있습니다.')

    eye = np.eye(n)
    residuals = {
        '생산유발계수 L = (I-Ad)^-1': float(np.max(np.abs((eye - Ad) @ L - eye))),
        '수입유발계수 M = Am·L': float(np.max(np.abs(Am @ L - M))),
        '부가가치유발계수 V = diag(v)·L': float(np.max(np.abs(v[:, None] * L - V))),
    }
    tol = 1e-6
    if max(residuals.values()) > tol:
        raise ValueError('계수 검증 실패: ' + json.dumps(residuals, ensure_ascii=False))

    tot = t['total']
    x = tot.vector_row('9790', codes)                 # 총투입 = 총산출 (백만원)
    inter_in = tot.vector_row('9590', codes)          # 중간투입계
    va = tot.vector_row('9690', codes)                # 부가가치계
    comp = tot.vector_row('9610', codes)              # 피용자보수
    imp_inter = t['imp'].vector_row('9590', codes)    # 수입 중간투입계
    exports = tot.vector_col(codes, '9140')
    imports = tot.vector_col(codes, '9329')
    if not imports.any():
        imports = tot.vector_col(codes, '9321')
    supply = tot.vector_col(codes, '9390')
    inter_dem = tot.vector_col(codes, '9090')
    tot_dem = tot.vector_col(codes, '9290')
    hh_dom = t['dom'].vector_col(codes, '9111')       # 국산품 가계소비 (가격지수 가중치)
    fd_dom = t['dom'].matrix(codes, FINAL_DEMAND)     # 국산품 최종수요 항목별 (백만원)

    colsum = L.sum(axis=0)
    rowsum = L.sum(axis=1)
    backward = colsum / colsum.mean()
    forward = rowsum / rowsum.mean()

    def safe_div(a, b):
        a = np.asarray(a, float)
        b = np.asarray(b, float)
        out = np.zeros_like(a)
        np.divide(a, b, out=out, where=np.abs(b) > 1e-12)
        return out

    DATA[level] = dict(
        tables=tables, order=order, codes=codes, names=names, index={c: i for i, c in enumerate(codes)},
        Ad=Ad, Am=Am, L=L, M=M, V=V, v=v, x=x, inter_in=inter_in, va=va, comp=comp,
        imp_inter=imp_inter, exports=exports, imports=imports, supply=supply,
        inter_dem=inter_dem, tot_dem=tot_dem, hh_dom=hh_dom, fd_dom=fd_dom,
        colsum=colsum, rowsum=rowsum, backward=backward, forward=forward,
        Msum=M.sum(axis=0), Vsum=V.sum(axis=0), safe_div=safe_div,
    )

    fd_names = dict(t['fx'].cols)
    fd_rows = []
    for c in FINAL_DEMAND:
        fd_rows.append({
            'code': c, 'name': fd_names.get(c, c),
            'amount': float(fd_dom[:, FINAL_DEMAND.index(c)].sum()),
            'production': t['fx'].num('9811', c), 'imports': t['fm'].num('9811', c),
            'valueAdded': t['fv'].num('9811', c), 'share': t['fx'].num('9812', c),
        })

    summary = {
        'level': level, 'levelName': LEVEL_NAMES[level], 'sectors': n,
        'output': float(x.sum()), 'valueAdded': float(va.sum()),
        'vaRatio': float(va.sum() / x.sum()),
        'importInterShare': float(imp_inter.sum() / inter_in.sum()),
        'meanL': float(colsum.mean()), 'weightedL': float(np.average(colsum, weights=np.maximum(x, 0))),
        'meanV': float(V.sum(axis=0).mean()), 'meanM': float(M.sum(axis=0).mean()),
        'maxL': float(colsum.max()), 'maxLName': names[int(colsum.argmax())],
    }
    return emit({
        'level': level, 'levelName': LEVEL_NAMES[level],
        'sectors': [{'code': c, 'name': nm} for c, nm in zip(codes, names)],
        'sheets': order, 'residuals': residuals, 'summary': summary, 'finalDemand': fd_rows,
    })


def need(level):
    if level not in DATA:
        raise ValueError('먼저 ' + LEVEL_NAMES.get(level, level) + ' 자료를 불러오세요.')
    return DATA[level]


def explore(level, sheet, rowcode):
    d = need(level)
    tb = d['tables'].get(sheet)
    if tb is None:
        raise ValueError('시트를 찾을 수 없습니다: ' + sheet)
    rows = [{'code': c, 'name': nm} for c, nm in tb.rlist]
    if rowcode not in tb.ri:
        rowcode = rows[0]['code']
    r = tb.rows[tb.ri[rowcode]]
    cells = []
    for c, nm in tb.cols:
        j = tb.ci[c]
        cells.append({'code': c, 'name': nm, 'value': clean(r[j] if j < len(r) else None),
                      'kind': 'sector' if is_sector(c) else 'total'})
    return emit({'rows': rows, 'selected': rowcode, 'name': dict(tb.rlist).get(rowcode, ''),
                 'unit': sheet_unit(sheet, rowcode), 'title': label(tb.rows[0][0]) if tb.rows and tb.rows[0] else sheet,
                 'cells': cells})


def link_type(b, f):
    if b >= 1 and f >= 1:
        return '중간재 제조형(전후방 모두 높음)'
    if b >= 1:
        return '최종재 제조형(후방 높음)'
    if f >= 1:
        return '중간재 기반형(전방 높음)'
    return '독립형(전후방 모두 낮음)'


def overview(level):
    d = need(level)
    sd = d['safe_div']
    va_ratio = sd(d['va'], d['x'])
    inter_ratio = sd(d['inter_in'], d['x'])
    imp_inter_share = sd(d['imp_inter'], d['inter_in'])
    export_ratio = sd(d['exports'], d['x'])
    import_ratio = sd(d['imports'], d['supply'])
    labor_share = sd(d['comp'], d['va'])
    inter_dem_ratio = sd(d['inter_dem'], d['tot_dem'])
    rows = []
    for i, (c, nm) in enumerate(zip(d['codes'], d['names'])):
        b, f = float(d['backward'][i]), float(d['forward'][i])
        rows.append({
            'code': c, 'name': nm, 'output': float(d['x'][i]), 'valueAdded': float(d['va'][i]),
            'vaRatio': float(va_ratio[i]), 'interRatio': float(inter_ratio[i]),
            'importInterShare': float(imp_inter_share[i]), 'exportRatio': float(export_ratio[i]),
            'importRatio': float(import_ratio[i]), 'laborShare': float(labor_share[i]),
            'interDemandRatio': float(inter_dem_ratio[i]),
            'L': float(d['colsum'][i]), 'V': float(d['Vsum'][i]), 'M': float(d['Msum'][i]),
            'backward': b, 'forward': f, 'type': link_type(b, f),
        })
    return emit({'rows': rows})


def detail(level, code):
    d = need(level)
    if code not in d['index']:
        raise ValueError('산업 코드를 찾을 수 없습니다: ' + code)
    j = d['index'][code]
    codes, names = d['codes'], d['names']
    tot = d['tables'][SHEETS['total']]
    dom = d['tables'][SHEETS['dom']]
    imp = d['tables'][SHEETS['imp']]

    def top(values, k=10, extra=None):
        idx = np.argsort(-values)[:k]
        out = []
        for i in idx:
            if values[i] <= 0:
                continue
            item = {'code': codes[i], 'name': names[i], 'value': float(values[i])}
            if extra:
                item.update({key: float(arr[i]) for key, arr in extra.items()})
            out.append(item)
        return out

    inputs_dom = dom.vector_col(codes, code)
    inputs_imp = imp.vector_col(codes, code)
    inputs = inputs_dom + inputs_imp
    sales = tot.vector_row(code, codes)
    fd_names = dict(tot.cols)
    fd = [{'code': c, 'name': fd_names.get(c, c), 'value': tot.num(code, c)} for c in FINAL_DEMAND]
    L = d['L']
    induced = L[:, j].copy()
    return emit({
        'code': code, 'name': names[j],
        'output': float(d['x'][j]), 'valueAdded': float(d['va'][j]), 'interInput': float(d['inter_in'][j]),
        'importInter': float(d['imp_inter'][j]), 'L': float(d['colsum'][j]), 'V': float(d['Vsum'][j]),
        'M': float(d['Msum'][j]), 'backward': float(d['backward'][j]), 'forward': float(d['forward'][j]),
        'type': link_type(float(d['backward'][j]), float(d['forward'][j])),
        'inputs': top(inputs, extra={'domestic': inputs_dom, 'imported': inputs_imp}),
        'sales': top(sales),
        'finalDemand': fd, 'interDemand': tot.num(code, '9090'),
        'induced': top(induced),
    })


def simulate(level, payload):
    d = need(level)
    shocks = json.loads(payload)
    f = np.zeros(len(d['codes']))
    for s in shocks:
        a = float(s['amount'])
        if not np.isfinite(a) or a == 0:
            raise ValueError('수요 변화액은 0이 아닌 유한한 수여야 합니다.')
        if s['code'] not in d['index']:
            raise ValueError('산업 코드를 찾을 수 없습니다: ' + str(s['code']))
        f[d['index'][s['code']]] += a
    if not np.abs(f).sum() > 0:
        raise ValueError('한 산업 이상에 수요 변화액을 입력하세요.')
    x = d['L'] @ f
    m = d['M'] @ f
    v = d['V'] @ f
    base = np.where(np.abs(d['x']) > 1e-12, d['x'], np.nan)
    pct = x / base * 100
    rows = [{'code': c, 'name': nm, 'production': float(a), 'imports': float(b), 'valueAdded': float(e),
             'pct': (None if not np.isfinite(p) else float(p))}
            for c, nm, a, b, e, p in zip(d['codes'], d['names'], x, m, v, pct)]
    rows.sort(key=lambda r: abs(r['production']), reverse=True)
    demand = float(f.sum())
    return emit({
        'demand': demand, 'production': float(x.sum()), 'imports': float(m.sum()), 'valueAdded': float(v.sum()),
        'direct': float(f.sum()), 'indirect': float(x.sum() - f.sum()),
        'multiplier': float(x.sum() / demand) if demand else None,
        'gdpShare': float(v.sum() / d['va'].sum() * 100),
        'rows': rows,
    })


def price(level, payload):
    """비용상승의 가격파급 (레온티에프 가격모형, 국산품 가격 기준)

    p' = pm' Am L + v' L  이므로
      - 수입품 i 가격 r% 상승  ->  Δp_j = r · (Am L)_ij = r · M_ij
      - 부문 i 부가가치(임금·이윤 등) r% 상승  ->  Δp_j = r · v_i · L_ij
    """
    d = need(level)
    shocks = json.loads(payload)
    dp = np.zeros(len(d['codes']))
    for s in shocks:
        r = float(s['pct']) / 100.0
        if not np.isfinite(r) or r == 0:
            raise ValueError('상승률은 0이 아닌 유한한 수여야 합니다.')
        i = d['index'].get(s['code'])
        if i is None:
            raise ValueError('산업 코드를 찾을 수 없습니다: ' + str(s['code']))
        if s['kind'] == 'import':
            dp += r * d['M'][i, :]
        else:
            dp += r * d['v'][i] * d['L'][i, :]
    w_hh = np.maximum(d['hh_dom'], 0)
    w_x = np.maximum(d['x'], 0)
    rows = [{'code': c, 'name': nm, 'pct': float(p * 100)} for c, nm, p in zip(d['codes'], d['names'], dp)]
    rows.sort(key=lambda r: abs(r['pct']), reverse=True)
    return emit({
        'consumer': float(np.average(dp, weights=w_hh) * 100) if w_hh.sum() > 0 else None,
        'producer': float(np.average(dp, weights=w_x) * 100) if w_x.sum() > 0 else None,
        'rows': rows,
    })


def compare(level, payload):
    """[추가 기능] 여러 산업에 같은 금액의 국산품 최종수요를 각각 넣고 효과를 나란히 비교한다.

    입력: {"codes": ["31", "40", ...], "amount": 10000000}  (금액 단위: 백만원)
    산업마다 따로 계산한다(합산하지 않음).
      생산유발액   = L의 해당 열 합계 x 금액
      부가가치유발액 = V의 해당 열 합계 x 금액
      수입유발액   = M의 해당 열 합계 x 금액
    """
    d = need(level)
    p = json.loads(payload)
    amount = float(p['amount'])
    if not np.isfinite(amount) or amount == 0:
        raise ValueError('금액은 0이 아닌 수여야 합니다.')
    rows = []
    for code in p['codes']:
        if code not in d['index']:
            raise ValueError('산업 코드를 찾을 수 없습니다: ' + str(code))
        j = d['index'][code]
        rows.append({
            'code': code, 'name': d['names'][j],
            'production': float(d['colsum'][j] * amount),   # 생산유발액
            'multiplier': float(d['colsum'][j]),            # 승수(배)
            'valueAdded': float(d['Vsum'][j] * amount),     # 부가가치유발액
            'imports': float(d['Msum'][j] * amount),        # 수입유발액
            'backward': float(d['backward'][j]),            # 영향력계수
        })
    if not rows:
        raise ValueError('비교할 산업을 하나 이상 추가하세요.')
    return emit({'amount': amount, 'rows': rows})
