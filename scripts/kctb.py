#!/usr/bin/env python3
"""全国地质勘查成果直报系统（kctb.cgs.gov.cn）填报工具。

只保存草稿，不提交上报。默认 dry-run，加 --apply 才真正写库。

  python3 scripts/kctb.py login --dwcode <单位码>
  python3 scripts/kctb.py sheets --year 2026 --tbtype 1
  python3 scripts/kctb.py save 1 --xlsx 模板.xlsx --year 2026 --tbtype 1
  python3 scripts/kctb.py save 1 --xlsx 模板.xlsx --year 2026 --tbtype 1 --apply
  python3 scripts/kctb.py list 1 --year 2026 --tbtype 1
  python3 scripts/kctb.py delete 1 --year 2026 --tbtype 1 --record <id> --yes
  python3 scripts/kctb.py refresh-dicts

凭证通过环境变量或交互输入，不写入文件：
  KCTB_USER, KCTB_PASSWORD, KCTB_DWCODE, KCTB_HOST
"""
import argparse, csv, json, os, ssl, subprocess, sys, tempfile, warnings

warnings.filterwarnings('ignore', module='urllib3')

# 管道/重定向下 Windows 会按 cp936 编码，读方按 UTF-8 解会乱码
if not sys.stdout.isatty() and os.environ.get('PYTHONIOENCODING') is None:
    try:
        sys.stdout.reconfigure(encoding='utf-8')
        sys.stderr.reconfigure(encoding='utf-8')
    except AttributeError:
        pass

try:
    import requests
    from requests.adapters import HTTPAdapter
    from lxml import html
    from openpyxl import load_workbook
except ImportError:
    sys.exit('缺少依赖：pip install requests lxml openpyxl')

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DICTS = os.path.join(ROOT, 'dicts')
HOST = os.environ.get('KCTB_HOST', 'https://kctb.cgs.gov.cn')
UA = 'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0 Safari/537.36'

# 附表 1 的 31 行工作类别，提交时按 DOM 顺序逐行对齐，缺行必须传空串占位
ROWS1 = ['0101', '0201', '0202', '0203', '0204', '0205', '0301', '0401', '0402', '0501',
         '0607', '0601', '0602', '0603', '0604', '0605', '0606', '0608', '0609',
         '0701', '0702', '0703', '1007', '1001', '1002', '1003', '1004', '1005',
         '1006', '1008', '1009']
ROWS6 = ['0100', '0101', '0102', '0103', '0200', '0201', '0202', '0203', '0204',
         '0301', '0302', '0303', '0401', '0402', '0500']

DL1 = {'区域地质调查': '01', '区域地球物理调查': '02', '区域地球化学调查': '03',
       '遥感地质调查': '04', '区域海洋地质调查': '05', '1:5万区域地质矿产调查': '06',
       '其他': '07', '矿产远景调查': '10'}
DL6 = {'水文地质调查评价': '01', '环境地质调查评价': '02', '地质灾害调查': '03',
       '其他': '04', '工程地质调查': '05'}
DL7 = {'自然资源综合调查': '01', '其他': '02'}
XMLX9 = {'地质调查与评价项目': '1', '预查、普查和详查项目': '2',
         '勘探和矿山建设项目': '3', '综合研究和信息服务项目': '4'}
JD9 = {'预查': '1', '普查': '2', '详查': '3', '勘探': '4'}
JD2 = {'普查': '0', '详查': '3', '勘探': '4'}
GMS2 = {'大型': '0', '中型': '1', '小型': '2', '其它': '', '其他': ''}

SHEETS = {1: '/jcdzdc', 2: '/tb02', 6: '/sgh', 7: '/zrzydc', 9: '/jwkczykc', 10: '/dzzlxxgl'}


# ---------- 基础 ----------

def read_dict(name):
    path = os.path.join(DICTS, name)
    if not os.path.exists(path):
        sys.exit(f'缺少字典 {name}，先运行 refresh-dicts')
    with open(path, encoding='utf-8-sig') as f:
        return list(csv.DictReader(f))


def decode(resp):
    raw = resp.content
    if raw[:1] == b'{':
        try:
            return raw.decode('utf-8')
        except UnicodeDecodeError:
            pass
    for enc in ('utf-8', 'gbk'):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return resp.text


def _legacy_tls_adapter():
    """站点仍是老 TLS 栈，Python 3.12 + OpenSSL 3 默认禁用 legacy 重协商。

    KCTB_LEGACY_TLS=0 可关闭（站点升级后）。
    """
    ctx = ssl.create_default_context()
    ctx.options |= getattr(ssl, 'OP_LEGACY_SERVER_CONNECT', 0x4)

    class _Adapter(HTTPAdapter):
        def init_poolmanager(self, *args, **kwargs):
            kwargs['ssl_context'] = ctx
            return super().init_poolmanager(*args, **kwargs)

    return _Adapter()


def new_session():
    s = requests.Session()
    s.headers.update({'User-Agent': UA})
    if os.environ.get('KCTB_LEGACY_TLS', '1') != '0':
        s.mount('https://', _legacy_tls_adapter())
    return s


def _is_login_page(resp):
    text = resp.text if resp.text else ''
    if 'signupForm' in text or 'validateCode' in text:
        return True
    try:
        resp.json()
        return False
    except ValueError:
        return True


def _guard(resp, what):
    """会话过期时服务端可能返回登录页 HTML，也可能返回 {code:"1", msg:"未登录或登录超时"}。"""
    if _is_login_page(resp):
        sys.exit(f'{what}失败：会话已过期，请重新运行 login')


def payload(resp, what):
    _guard(resp, what)
    try:
        data = resp.json()
    except ValueError:
        sys.exit(f'{what}失败：返回不是 JSON，请重新运行 login')
    if isinstance(data, dict) and data.get('code') not in (None, 0, '0'):
        msg = str(data.get('msg') or data.get('error') or '未知错误')
        if '登录' in msg or '超时' in msg:
            sys.exit(f'{what}失败：会话已过期（{msg}），请重新运行 login')
        sys.exit(f'{what}失败：{msg}')
    return data


def session(cookie_path):
    s = new_session()
    if not os.path.exists(cookie_path):
        sys.exit(f'未登录：{cookie_path} 不存在，先运行 login')
    for k, v in json.load(open(cookie_path)).items():
        s.cookies.set(k, v, domain=HOST.split('//')[1].rstrip('/'))
    return s


def save_session(s, cookie_path):
    parent = os.path.dirname(os.path.abspath(cookie_path))
    os.makedirs(parent, exist_ok=True)
    json.dump(dict(s.cookies), open(cookie_path, 'w'))


def num(v, decimal=False):
    if v is None or v == '':
        return ''
    try:
        return f'{float(v):.1f}' if decimal else str(int(float(v)))
    except (TypeError, ValueError):
        return str(v)


def parse_dms(v):
    parts = [p for p in str(v or '').replace('，', '.').replace(',', '.').split('.') if p.strip()]
    if len(parts) == 3:
        parts.append('00')
    if len(parts) != 4:
        sys.exit(f'坐标格式错误：{v!r}，应为 度.分.秒.秒小数')
    return parts


def where(args):
    return {'dwcode': args.dwcode, 'tbtype': args.tbtype, 'year': args.year}


# ---------- 登录 ----------

def cmd_login(a):
    user = a.user or os.environ.get('KCTB_USER')
    pwd = a.password or os.environ.get('KCTB_PASSWORD')
    if not user:
        user = input('账号: ').strip()
    if not pwd:
        import getpass
        pwd = getpass.getpass('密码: ')
    s = new_session()
    for i in range(1, 9):
        img = s.get(f'{HOST}/captcha/captchaImage?type=char', timeout=20)
        path = os.path.join(tempfile.gettempdir(), 'kctb_captcha.jpg')
        open(path, 'wb').write(img.content)
        code = ''
        if a.ocr:
            code = subprocess.run([a.ocr, path], capture_output=True, text=True).stdout
            code = ''.join(ch for ch in code if ch.isalnum())
        if not code:
            print(f'验证码图片：{path}')
            code = input('验证码: ').strip()
        r = s.post(f'{HOST}/login',
                   data={'username': user, 'password': pwd, 'validateCode': code, 'rememberMe': 'false'},
                   headers={'X-Requested-With': 'XMLHttpRequest', 'Referer': f'{HOST}/login'}, timeout=20)
        if r.json().get('code') == 0:
            save_session(s, a.cookie)
            print(f'登录成功，会话已保存到 {a.cookie}')
            return
        print(f'第{i}次失败：{r.json().get("msg")}')
    sys.exit('登录失败')


# ---------- 表状态 ----------

def sheet_list(s, year, tbtype):
    r = s.post(f'{HOST}/tbsy/sylist', data={'pageSize': 50, 'pageNum': 1, 'year': year, 'tbtype': tbtype},
               headers={'X-Requested-With': 'XMLHttpRequest'}, timeout=20)
    return payload(r, '读取附表状态')['rows']


def sheet_state(s, args, bbcode):
    row = next((r for r in sheet_list(s, args.year, args.tbtype) if str(r['bbcode']) == str(bbcode)), None)
    if row is None:
        sys.exit(f'该期次没有附表 {bbcode}')
    if not row.get('statusid'):
        sys.exit(f'附表 {bbcode} 本期未开放填报')
    if str(row['bbstatus']) not in ('0', '1', '2'):
        sys.exit(f'附表 {bbcode} 当前状态 {row["bbstatus"]}，不可填写（已提交或已锁定）')
    return row


def fetch_form(s, path, params):
    r = s.get(f'{HOST}{path}', params=params, timeout=30)
    if 'name="xmname"' not in r.text and 'name="zycz"' not in r.text:
        _guard(r, f'打开填报表单 {path}')
        sys.exit(f'打开填报表单失败 {path}：{decode(r)[:200]}')
    return r.text


def build_payload(form_html, overrides):
    """按表单 DOM 顺序序列化，重复同名字段保持原始顺序——服务端靠位置对齐。"""
    doc = html.fromstring(form_html)
    pairs = []
    for el in doc.xpath('//input[@name] | //select[@name] | //textarea[@name]'):
        if el.get('disabled') is not None:
            continue
        name, eid = el.get('name'), el.get('id')
        kind = el.tag if el.tag in ('select', 'textarea') else (el.get('type') or 'text')
        if kind in ('radio', 'checkbox'):
            if el.get('checked') is None:
                continue
            val = el.get('value') or ''
        elif el.tag == 'select':
            picked = el.xpath('.//option[@selected]')
            val = picked[0].get('value') if picked else ''
        elif el.tag == 'textarea':
            val = el.text_content() or ''
        else:
            val = el.get('value') or ''
        if eid in overrides:
            val = overrides[eid]
        pairs.append((name, val))
    return pairs


def expand(pairs, buckets):
    """把只出现一次的动态字段（矿种行、工作类别行）展开成多行提交。"""
    out = []
    for name, val in pairs:
        if name in buckets:
            out.extend((name, x) for x in buckets.pop(name))
        else:
            out.append((name, val))
    return out


def post_save(s, url, pairs, referer, apply_):
    if not apply_:
        return None
    r = s.post(f'{HOST}{url}', data=pairs,
               headers={'X-Requested-With': 'XMLHttpRequest', 'Referer': f'{HOST}{referer}'}, timeout=60)
    return decode(r).strip()


# ---------- 地区 ----------

def resolve_area(s, prov_name, city_name, county_name, strict_county=True):
    sf = next((r['省码'] for r in read_dict('省份.csv') if r['省份'] == prov_name), None)
    if not sf:
        sys.exit(f'省份不在字典：{prov_name}')
    cache_path = os.path.join(DICTS, f'市县_{sf}.csv')
    if os.path.exists(cache_path):
        rows = read_dict(os.path.basename(cache_path))
        city = next((r for r in rows if r['市名'] == city_name), None)
        county = next((r['区县码'] for r in rows if r['市名'] == city_name and r['区县名'] == county_name), '') if city else ''
    else:
        city = None
    if city is None:
        data = s.get(f'{HOST}/dwzd/szList', params={'sfcode': sf}, timeout=20).json()
        hits = [d for d in data if d.get('cantname') == city_name]
        if not hits:
            sys.exit(f'市州不在字典：{prov_name}/{city_name}')
        city = {'市码': hits[0]['cantcode'], '市名': hits[0]['cantname']}
        county = ''
    city_code = city['市码']
    if county_name and not county:
        data = s.get(f'{HOST}/dwzd/qxList', params={'szcode': city_code}, timeout=20).json()
        county = next((d['cantcode'] for d in data if d.get('cantname') == county_name), '')
        if not county:
            if strict_county:
                sys.exit(f'县区不在字典：{city_name}/{county_name}（系统字典可能陈旧）')
            print(f'⚠ 县区「{county_name}」不在字典，留空继续', file=sys.stderr)
    return sf, city_code, county


# ---------- 读模板 ----------

def sheet_rows(path, worksheet, group=True):
    wb = load_workbook(path, data_only=True)
    if worksheet not in wb.sheetnames:
        sys.exit(f'模板缺少工作表「{worksheet}」')
    ws = wb[worksheet]
    heads = [c.value for c in ws[2]]
    col = {str(h).lstrip('*'): i for i, h in enumerate(heads) if h}
    rows = []
    for row in ws.iter_rows(min_row=3, values_only=True):
        if not any(row):
            continue
        rec = {k: row[i] for k, i in col.items()}
        if not group:
            if str(rec.get('备注') or '').startswith('示例'):
                continue
            return rec
        name = str(rec.get('项目名称') or '').strip()
        if not name or name.startswith('【示例】'):
            continue
        rows.append(rec)
    if not group:
        sys.exit(f'「{worksheet}」没有数据行（示例行会自动跳过）')
    groups = {}
    for rec in rows:
        groups.setdefault(str(rec['项目名称']).strip(), []).append(rec)
    if not groups:
        sys.exit(f'「{worksheet}」没有可导入的项目（【示例】开头的行会自动跳过）')
    return groups


# ---------- 各表保存 ----------

def pick(projects, args):
    wanted = getattr(args, 'project', None)
    if not wanted:
        return projects
    if wanted not in projects:
        sys.exit(f'模板里没有项目「{wanted}」，现有：' + '、'.join(list(projects)[:5]))
    return {wanted: projects[wanted]}


def run_projects(projects, args, fn):
    """逐项目执行：单条失败不中断整批，最后汇总。"""
    ok, fail = [], []
    items = pick(projects, args)
    for name in items:
        try:
            fn(name, items[name])
            ok.append(name)
        except SystemExit as e:
            fail.append((name, str(e)))
            print(f'✗ {name}：{e}', file=sys.stderr)
        except Exception as e:
            fail.append((name, f'{type(e).__name__}: {e}'))
            print(f'✗ {name}：{type(e).__name__}: {e}', file=sys.stderr)
    print(f'\n完成 {len(ok)} 条，失败 {len(fail)} 条')
    for n, why in fail:
        print(f'  失败：{n} — {why}')
    return {'ok': ok, 'fail': fail}


AREA7_PARAMS = '/zrzydc/zrzydctb'
AREA11_PARAMS = '/jcdzfb/jcdzfbtb'


def save1(s, args, st, apply_):
    projects = sheet_rows(args.xlsx, '附表1')
    form = fetch_form(s, '/jcdzdc/jcdzdctb',
                      {'bbcode': 1, 'year': args.year, 'tbtype': args.tbtype, 'bbstatus': st['bbstatus'],
                       'statusid': st['statusid'], 'dwcode': args.dwcode, 'btitle': '', 'dwlbcode': '0'})
    xl = read_dict('附表1_小类.csv')
    blc = read_dict('附表1_比例尺.csv')

    def do(name, items):
        p = items[0]
        sf, city, county = resolve_area(s, p['省份'], p['市州'], p['县区'])
        dl = DL1.get(str(p['资金指向大类']).strip())
        xl_hit = next((r for r in xl if r['名称'] == str(p['资金指向小类']).strip()), None)
        if not dl or not xl_hit:
            sys.exit('资金大类/小类不在字典')
        xl_code = xl_hit['小类码']
        blc_hit = next((r for r in blc if r['小类码'] == xl_code and r['比例尺名称'] == str(p['资金指向比例尺']).strip()), None)
        if not blc_hit:
            sys.exit('比例尺不属于所选小类')
        blc_code = blc_hit['比例尺码']
        by_row = {}
        for it in items:
            code = str(it.get('工作类别码') or '').split('.')[0].zfill(4)
            if code not in ROWS1:
                sys.exit(f'工作类别码 {code} 不在 31 行内')
            by_row[code] = it
        if xl_code not in by_row:
            sys.exit(f'资金指向小类 {xl_code} 没有对应的数据行')
        funds = [num(p.get(k), True) or '0.0' for k in ('中央财政(万元)', '地方财政(万元)', '社会资金(万元)')]
        ov = {'xmname': name, 'xmcate': '1' if str(p.get('项目类别') or '').strip() == '续作' else '0',
              'sssf': sf, 'ssds': city, 'ssxq': county,
              'fzrxm': p.get('负责人姓名') or '', 'fzrdh': str(p.get('负责人手机') or ''),
              'zycz': funds[0], 'dfcz': funds[1], 'shzj': funds[2],
              'zjzxdl': dl, 'zjzxxl': xl_code, 'zjzxblc': blc_code,
              'zt': num(p.get('钻探(米)'), True) or '0.0', 'kt': num(p.get('坑探(米)'), True) or '0.0',
              'ct': num(p.get('槽探(m³)'), True) or '0.0', 'qj': num(p.get('浅井(米)'), True) or '0.0',
              'sfzjtr': '1' if all(float(x) == 0 for x in funds) else ''}
        for r in ROWS1:
            it = by_row.get(r)
            ov[f'blc{r}'] = blc_code if it else ''
            ov[f'bnwctfs{r}'] = num(it.get('本年完成图幅数')) if it else ''
            ov[f'bnwcmj{r}'] = num(it.get('本年完成面积(k㎡)'), True) if it else ''
            ov[f'bnsstfs{r}'] = num(it.get('本年实施图幅数')) if it else ''
            ov[f'bnssmj{r}'] = num(it.get('本年实施面积(k㎡)'), True) if it else ''
            ov[f'xmtfh{r}'] = str(it.get('项目图幅号') or '') if it else ''
            ov[f'bz{r}'] = str(it.get('备注') or '') if it else ''
        pairs = build_payload(form, ov)
        msg = post_save(s, '/jcdzdc/saveData_2023', pairs, '/jcdzdc/jcdzdctb', apply_)
        print(f'{name}: {msg if apply_ else "dry-run 通过，" + str(len(pairs)) + " 个参数，矩阵行 " + xl_code}')

    return run_projects(projects, args, do)


def save6(s, args, st, apply_):
    projects = sheet_rows(args.xlsx, '附表6')
    form = fetch_form(s, '/sgh/sghtb',
                      {'bbcode': 6, 'year': args.year, 'tbtype': args.tbtype, 'bbstatus': st['bbstatus'],
                       'waterid': '', 'statusid': st['statusid'], 'dwcode': args.dwcode,
                       'btitle': '', 'dwlbcode': '0'})
    xl = read_dict('附表6_小类.csv')
    blc = read_dict('附表6_比例尺.csv')

    def do(name, items):
        p = items[0]
        sf, city, county = resolve_area(s, p['省份'], p['市州'], p['县区'])
        dl = DL6.get(str(p['资金指向大类']).strip())
        xl_hit = next((r for r in xl if r['名称'] == str(p['资金指向小类']).strip()), None)
        if not dl or not xl_hit:
            sys.exit('资金大类/小类不在字典')
        xl_code = xl_hit['小类码']
        blc_hit = next((r for r in blc if r['小类码'] == xl_code and r['比例尺名称'] == str(p['资金指向比例尺']).strip()), None)
        if not blc_hit:
            sys.exit('比例尺不属于所选小类')
        blc_code = blc_hit['比例尺码']
        by_row = {}
        for it in items:
            code = str(it.get('工作类别码') or '').split('.')[0].zfill(4)
            if code not in ROWS6:
                sys.exit(f'工作类别码 {code} 不在 15 行内')
            by_row[code] = it
        if xl_code not in by_row:
            sys.exit(f'资金指向小类 {xl_code} 没有对应的数据行')
        lon = [parse_dms(p.get(f'经度{i}')) for i in range(1, 5)]
        lat = [parse_dms(p.get(f'纬度{i}')) for i in range(1, 5)]
        if lon[0] != lon[3] or lat[0] != lat[3]:
            sys.exit('附表6 要求第 4 点与第 1 点相同（首尾闭合）')
        funds = [num(p.get(k), True) or '0.0' for k in ('中央财政(万元)', '地方财政(万元)', '社会资金(万元)')]
        ov = {'xmname': name, 'xmcate': '1' if str(p.get('项目类别') or '').strip() == '续作' else '0',
              'sssf': sf, 'ssds': city, 'fzrxm': p.get('负责人姓名') or '', 'fzrdh': str(p.get('负责人手机') or ''),
              'zycz': funds[0], 'dfcz': funds[1], 'shzj': funds[2],
              'dl': dl, 'xl': xl_code, 'blc': blc_code}
        if county:
            ov['ssxq'] = county
        for i, suffix in enumerate(['', '1', '2', '3']):
            ov['lonD' + suffix], ov['lonF' + suffix], ov['lonM' + suffix], ov['lonMx' + suffix] = lon[i]
            ov['latD' + suffix], ov['latF' + suffix], ov['latM' + suffix], ov['latMx' + suffix] = lat[i]
        for r in ROWS6:
            it = by_row.get(r)
            ov[f'blc{r}'] = blc_code if it else ''
            ov[f'nowyear{r}'] = num(it.get('本年度完成面积(k㎡)')) if it else ''
            ov[f'xmtfh{r}'] = (str(it.get('项目图幅号') or '').strip() or '0') if it else ''
            ov[f'bz{r}'] = str(it.get('备注') or '') if it else ''
        pairs = build_payload(form, ov)
        msg = post_save(s, '/sgh/saveData_2023', pairs, '/sgh/sghtb', apply_)
        print(f'{name}: {msg if apply_ else "dry-run 通过，" + str(len(pairs)) + " 个参数，矩阵行 " + xl_code}')

    return run_projects(projects, args, do)


def _single_row_common(s, args, st, path, form_params, ov, post, referer, apply_, name):
    # 单行表的隐藏域是「新增一条」的占位主键，每条必须重取表单
    form = fetch_form(s, path, form_params)
    pairs = build_payload(form, ov)
    msg = post_save(s, post, pairs, referer, apply_)
    print(f'{name}: {msg if apply_ else "dry-run 通过，" + str(len(pairs)) + " 个参数"}')


def save7(s, args, st, apply_):
    projects = sheet_rows(args.xlsx, '附表7')

    def do(name, items):
        p = items[0]
        sf, city, county = resolve_area(s, p['省份'], p['市州'], p['县区'], strict_county=False)
        dl = DL7.get(str(p['工作大类']).strip())
        if not dl:
            sys.exit('工作大类不在字典')
        funds = [num(p.get(k), True) or '0.0' for k in ('中央财政(万元)', '地方财政(万元)', '社会资金(万元)')]
        ov = {'xmname': name, 'sssf': sf, 'ssds': city,
              'fzrxm': p.get('负责人姓名') or '', 'fzrdh': str(p.get('负责人手机') or ''),
              'zycz': funds[0], 'dfcz': funds[1], 'shzj': funds[2], 'zjzxdl': dl,
              'sfzjtr': '1' if all(float(x) == 0 for x in funds) else ''}
        if county:
            ov['ssxq'] = county
        _single_row_common(s, args, st, '/zrzydc/zrzydctb',
                           {'bbcode': 7, 'year': args.year, 'tbtype': args.tbtype, 'bbstatus': st['bbstatus'],
                            'statusid': st['statusid'], 'dwcode': args.dwcode, 'btitle': '', 'dwlbcode': '0'},
                           ov, '/zrzydc/saveData_2023', '/zrzydc/zrzydctb', apply_, name)

    return run_projects(projects, args, do)


def save11(s, args, st, apply_):
    projects = sheet_rows(args.xlsx, '附表1-1')
    xl = {'地质科学研究': '08', '技术方法创新': '09', '各类报告编写': '11'}

    def do(name, items):
        p = items[0]
        sf, city, county = resolve_area(s, p['省份'], p['市州'], p.get('县区'), strict_county=False)
        dl = xl.get(str(p.get('资金大类') or '').strip())
        if not dl:
            sys.exit('资金大类不在字典（地质科学研究/技术方法创新/各类报告编写）')
        funds = [num(p.get(k), True) or '0.0' for k in ('中央财政(万元)', '地方财政(万元)', '社会资金(万元)')]
        ov = {'xmname': name, 'xmcate': '1' if str(p.get('项目类别') or '').strip() == '续作' else '0',
              'sssf': sf, 'ssds': city,
              'fzrxm': p.get('负责人姓名') or '', 'fzrdh': str(p.get('负责人手机') or ''),
              'zycz': funds[0], 'dfcz': funds[1], 'shzj': funds[2], 'zjzxdl': dl,
              'zt': num(p.get('钻探(米)'), True) or '0.0', 'kt': num(p.get('坑探(米)'), True) or '0.0',
              'ct': num(p.get('槽探(m³)'), True) or '0.0', 'qj': num(p.get('浅井(米)'), True) or '0.0',
              'bz': str(p.get('备注') or ''),
              'sfzjtr': '1' if all(float(x) == 0 for x in funds) else ''}
        _single_row_common(s, args, st, '/jcdzfb/jcdzfbtb',
                           {'bbcode': 11, 'year': args.year, 'tbtype': args.tbtype, 'bbstatus': st['bbstatus'],
                            'statusid': st['statusid'], 'dwcode': args.dwcode, 'btitle': '', 'dwlbcode': '0'},
                           ov, '/jcdzfb/saveData_2023', '/jcdzfb/jcdzfbtb', apply_, name)

    return run_projects(projects, args, do)


def save10(s, args, apply_):
    p = sheet_rows(args.xlsx, '附表10', group=False)
    form = fetch_form(s, '/tbsy/tb', {'bbcode': 10, 'year': args.year, 'tbtype': args.tbtype, 'bbstatus': ''})
    fields = [('中央财政投入(万元)', 'zycz', 1), ('地方财政投入(万元)', 'dfcz', 1),
              ('社会资金投入(万元)', 'qtzj', 1), ('本年投入资金(万元)', 'hj', 1),
              ('区域地质(种)', 'qydz', 0), ('矿产地质(种)', 'kcdz', 0), ('油气地质(种)', 'yqdz', 0),
              ('海洋地质(种)', 'hydz', 0), ('水文工程(种)', 'swgc', 0), ('环境灾害(种)', 'hjzh', 0),
              ('物化遥(种)', 'yfw', 0), ('地质科研(种)', 'dzky', 0), ('其他(种)', 'qt', 0),
              ('合计(种)', 'hj2', 0), ('保护(种)', 'bh', 0), ('保密(种)', 'bm', 0), ('总数(种)', 'zs', 0),
              ('利用人次', 'lyrc', 0), ('利用份次', 'lyfc', 0), ('利用件次', 'lyjc', 0),
              ('网站点击数', 'wzdjs', 0), ('地质资料总量(种)', 'dzzlzj', 0),
              ('累计数字化数量(种)', 'ljsz', 0), ('当年数字化数量(种)', 'dnsjhsl', 0)]
    ov = {}
    total = 0.0
    for header, field, dec in fields:
        v = p.get(header)
        ov[field] = num(v, bool(dec)) if v not in (None, '') else ''
        try:
            total += abs(float(v))
        except (TypeError, ValueError):
            pass
    ov['bz'] = str(p.get('备注') or '')
    if total == 0 and not ov['bz']:
        sys.exit('附表10 不能全部为空：至少填一项非零数据或备注')
    pairs = build_payload(form, ov)
    msg = post_save(s, '/dzzlxxgl/saveData', pairs, '/tbsy/tb', apply_)
    print(f'附表10: {msg if apply_ else "dry-run 通过，" + str(len(pairs)) + " 个参数"}')


def save9(s, args, st, apply_):
    projects = sheet_rows(args.xlsx, '附表9')
    mine = sheet_rows(args.xlsx, '附表9_矿种')
    lj = sheet_rows(args.xlsx, '附表9_累计矿种')
    form = fetch_form(s, '/jwkczykc/jwkczykctb',
                      {'bbcode': 9, 'year': args.year, 'tbtype': args.tbtype, 'bbstatus': st['bbstatus'],
                       'statusid': st['statusid'], 'outsideid': '', 'dwcode': args.dwcode,
                       'btitle': '', 'dwlbcode': '0'})
    countries = {r['国家名称']: r['国家码'] for r in read_dict('国家.csv')}

    def do(name, items):
        p = items[0]
        xmlx = XMLX9.get(str(p['项目类型']).strip())
        jd = JD9.get(str(p['项目所处阶段']).strip())
        if not xmlx or not jd:
            sys.exit('项目类型或所处阶段不在枚举')
        concode = str(p.get('国家码') or '').strip() or countries.get(str(p['项目所在国家']).strip(), '')
        if not concode:
            sys.exit('国家不在字典，请在模板填国家码')
        rows_m = mine.get(name, [])
        rows_l = lj.get(name, [])
        if not rows_m or not rows_l:
            sys.exit('附表9 要求本年矿种与累计矿种各至少 1 行')

        def bucket(src):
            out = {k: [] for k in ('zcname', 'name', 'code', 'pjpw', 'a', 'b', 'scale')}
            for i, r in enumerate(src):
                kz = lookup_mineral(str(r['矿种名称']).strip(), r.get('矿种码'))
                out['zcname'].append('主要矿种' if i == 0 else '次要矿种')
                out['name'].append(f"{kz['矿种名称']}  {kz['计量单位']}")
                out['code'].append(kz['矿种码'])
                out['pjpw'].append(num(r.get('平均品位'), True))
                out['a'].append(num(r.get('已提交'), True))
                out['b'].append(num(r.get('已控制'), True))
                out['scale'].append(scale_of(r.get('已提交'), r.get('已控制'), kz['dtype'], kz['xtype']))
            return out

        m, l = bucket(rows_m), bucket(rows_l)
        ov = {'xmname': name, 'xmcode': str(p.get('项目编号') or '').strip(),
              'xmcate': '1' if str(p.get('项目性质') or '').strip() == '续作' else '0',
              'xmlx': xmlx, 'jdcode': jd, 'conname': str(p['项目所在国家']).strip(), 'concode': concode,
              'province': p['项目所在省市'], 'czr': p['出资人'], 'zjgsdw': p['勘查单位'],
              'coopoint': str(p.get('中心坐标') or ''), 'cooid': '',
              'shzjtr': num(p.get('社会资金投入(万元)'), True) or '0.0',
              'dfcztr': num(p.get('地方财政投入(万元)'), True) or '0.0',
              'hj': num(p.get('投资额度(万元)'), True) or '',
              'zt': num(p.get('钻探(米)'), True) or '0.0', 'kt': num(p.get('坑探(米)'), True) or '0.0',
              'ct': num(p.get('槽探(m³)'), True) or '0.0', 'qj': num(p.get('浅井(米)'), True) or '0.0',
              'bz': str(p.get('备注') or '')}
        pairs = build_payload(form, ov)
        pairs = expand(pairs, {'zcname': m['zcname'], 'kz_jldw': m['name'], 'kzxlcode': m['code'],
                               'pjpw': m['pjpw'], 'sssjys': m['a'], 'sss': m['b'], 'kcgm': m['scale'],
                               'zcnamelj': l['zcname'], 'kz_jldwlj': l['name'], 'kzxlcodelj': l['code'],
                               'sssjyslj': l['a'], 'ssslj': l['b'], 'kcgmlj': l['scale']})
        msg = post_save(s, '/jwkczykc/saveData', pairs, '/jwkczykc/jwkczykctb', apply_)
        print(f'{name}: {msg if apply_ else "dry-run 通过，" + str(len(pairs)) + " 个参数"}')

    return run_projects(projects, args, do)


def save2(s, args, st, apply_):
    projects = sheet_rows(args.xlsx, '附表2')
    mine = sheet_rows(args.xlsx, '附表2_矿种')
    lj = sheet_rows(args.xlsx, '附表2_累计矿种')
    form = fetch_form(s, '/tb02/probase',
                      {'bbcode': 2, 'year': args.year, 'tbtype': args.tbtype, 'dwlbcode': '',
                       'bbstatus': st['bbstatus'], 'statusid': st['statusid'], 'dwcode': args.dwcode, 'btitle': ''})
    funds_dict = read_dict('财政投入.csv')
    zy = {r['名称']: r['码'] for r in funds_dict if r['类型'] == '中央财政'}
    df = {r['名称']: r['码'] for r in funds_dict if r['类型'] == '地方财政'}

    def do(name, items):
        p = items[0]
        sf, city, county = resolve_area(s, p['省份'], p['市州'], p['县区'])
        if not mine.get(name) or not lj.get(name):
            sys.exit('附表2 要求本年矿种与累计矿种各至少 1 行')
        bnwc = '1' if str(p.get('本年完成阶段性勘查矿产地') or '').strip() == '是' else '0'
        zdcg = '0' if str(p.get('重要成果项目') or '').strip() == '是' else '1'
        bnxfx = {'新发现矿产地': '0', '提高规模级别矿产地': '1', '都不是': '2'}.get(
            str(p.get('新增矿产地类型') or '都不是').strip(), '2')
        if (bnwc == '1' or zdcg == '0') and not str(p.get('附件文件路径') or '').strip():
            sys.exit('附件为必传项，请先在系统中手工上传')

        def bucket(src, ljrow=False):
            keys = (('zcnamelj', 'kz_jldwlj', 'kzxlcodelj', 'tmzyllj', 'kzzyllj', 'tdzyllj', 'gmstrlj', 'jdcodelj')
                    if ljrow else ('zcname', 'jldw', 'kzxlcode', 'tmzyl', 'kzzyl', 'tdzyl', 'gmstr', 'jdcode'))
            out = {k: [] for k in keys}
            for i, r in enumerate(src):
                kz = lookup_mineral(str(r['矿种名称']).strip(), r.get('矿种码'))
                disp = f"{kz['矿种名称']}  {kz['计量单位']}"
                sc = GMS2.get(str(r.get('矿产规模') or '').strip() or '其它', '')
                jd = JD2.get(str(r.get('勘查阶段') or '').strip() or '普查', '0')
                head = '主要矿种' if i == 0 else '次要矿种'
                if ljrow:
                    out['zcnamelj'].append(head); out['kz_jldwlj'].append(disp); out['kzxlcodelj'].append(kz['矿种码'])
                    out['tmzyllj'].append(num(r.get('探明资源量'), True))
                    out['kzzyllj'].append(num(r.get('控制资源量'), True))
                    out['tdzyllj'].append(num(r.get('推断资源量'), True))
                    out['gmstrlj'].append(sc); out['jdcodelj'].append(jd)
                else:
                    out['zcname'].append(head); out['jldw'].append(disp); out['kzxlcode'].append(kz['矿种码'])
                    out['tmzyl'].append(num(r.get('探明资源量'), True))
                    out['kzzyl'].append(num(r.get('控制资源量'), True))
                    out['tdzyl'].append(num(r.get('推断资源量'), True))
                    out['gmstr'].append(sc); out['jdcode'].append(jd)
            return out

        m, l = bucket(mine[name]), bucket(lj[name], True)
        ov = {'xmname': name, 'xmcate': '1' if str(p.get('项目类别') or '').strip() == '续作' else '0',
              'dwsssf': sf, 'dwsssq': city, 'dwssqx': county,
              'kcqkmj': num(p.get('勘查区块面积(km²)'), True),
              'fzrxm': p.get('负责人姓名') or '', 'fzrdh': str(p.get('负责人手机') or ''),
              'zyczcode': zy.get(str(p.get('中央财政类型') or '').strip(), ''),
              'zycztr': num(p.get('中央财政金额(万元)'), True) or '0.0',
              'dfczcode': df.get(str(p.get('地方财政类型') or '').strip(), ''),
              'dfcztr': num(p.get('地方财政金额(万元)'), True) or '0.0',
              'gydktr': num(p.get('国有地勘单位金额'), True), 'gydktr_tzzt': str(p.get('国有地勘单位名称') or ''),
              'gnqytr': num(p.get('国有企业金额'), True), 'gnqytr_tzzt': str(p.get('国有企业名称') or ''),
              'myqytr': num(p.get('民营企业金额'), True), 'myqytr_tzzt': str(p.get('民营企业名称') or ''),
              'grtr': num(p.get('个人金额'), True), 'grtr_tzzt': str(p.get('个人名称') or ''),
              'gattr': num(p.get('港澳台企业金额'), True), 'gattr_tzzt': str(p.get('港澳台企业名称') or ''),
              'qtxwzjtr': num(p.get('其它涉外企业金额'), True), 'qtxwzjtr_tzzt': str(p.get('其它涉外企业名称') or ''),
              'qttrjr': num(p.get('其它金额'), True), 'qttrjr_tzzt': str(p.get('其它名称') or ''),
              'zt': num(p.get('钻探(米)'), True) or '0.0', 'ks': num(p.get('坑探(米)'), True) or '0.0',
              'ct': num(p.get('槽探(m³)'), True) or '0.0', 'qz': num(p.get('浅井(米)'), True) or '0.0',
              'bnwc': bnwc, 'zdcg': zdcg, 'bnxfx': bnxfx, 'bz': str(p.get('备注') or '')}
        lon = [str(p.get(f'经度{i}') or '').strip() for i in range(1, 5)]
        lat = [str(p.get(f'纬度{i}') or '').strip() for i in range(1, 5)]
        if any(lon) or any(lat):
            if not all(lon) or not all(lat):
                sys.exit('坐标须四组都填')
            for i, suffix in enumerate(['', '1', '2', '3']):
                ov['lonD' + suffix], ov['lonF' + suffix], ov['lonM' + suffix], ov['lonMx' + suffix] = parse_dms(lon[i])
                ov['latD' + suffix], ov['latF' + suffix], ov['latM' + suffix], ov['latMx' + suffix] = parse_dms(lat[i])
        pairs = build_payload(form, ov)
        kyq = [x.strip() for x in str(p.get('矿业权编号') or '').replace('；', ';').split(';') if x.strip()]
        pairs = expand(pairs, {'zcname': m['zcname'], 'jldw': m['jldw'], 'kzxlcode': m['kzxlcode'],
                               'tmzyl': m['tmzyl'], 'kzzyl': m['kzzyl'], 'tdzyl': m['tdzyl'],
                               'gmstr': m['gmstr'], 'jdcode': m['jdcode'], 'kyqid': kyq,
                               'zcnamelj': l['zcnamelj'], 'kz_jldwlj': l['kz_jldwlj'], 'kzxlcodelj': l['kzxlcodelj'],
                               'tmzyllj': l['tmzyllj'], 'kzzyllj': l['kzzyllj'], 'tdzyllj': l['tdzyllj'],
                               'gmstrlj': l['gmstrlj'], 'jdcodelj': l['jdcodelj']})
        msg = post_save(s, '/tb02/saveData_2023', pairs, '/tb02/probase', apply_)
        print(f'{name}: {msg if apply_ else "dry-run 通过，" + str(len(pairs)) + " 个参数"}')

    return run_projects(projects, args, do)


def lookup_mineral(name, code=None):
    rows = read_dict('矿种.csv')
    if code:
        hit = next((r for r in rows if r['矿种码'] == str(code)), None)
        if not hit:
            sys.exit(f'矿种码不在字典：{code}')
        return hit
    hits = [r for r in rows if r['矿种名称'] == name]
    if len(hits) != 1:
        sys.exit(f'矿种名称「{name}」匹配到 {len(hits)} 条，请在模板填矿种码')
    return hits[0]


def scale_of(a, b, dtype, xtype):
    try:
        total = float(a or 0) + float(b or 0)
        d, x = float(dtype), float(xtype)
    except (TypeError, ValueError):
        return ''
    if total == 0:
        return ''
    if total < x:
        return '2'
    if total <= d:
        return '1'
    return '0'


# ---------- 列表 / 删除 ----------

LIST = {
    1: ('/jcdzdc/selectJcdzdcList', 'surveyid', {'bbcode': 1}),
    2: ('/tb02/proList', 'baseid', {'bbcode': 2}),
    11: ('/jcdzfb/selectJcdzfbList', 'surveyid', {'bbcode': 11}),
    6: ('/sghList/list', 'waterid', {'bbcode': 6}),
    7: ('/zrzydc/selectZrzydcList', 'zrzyid', {'bbcode': 7}),
    9: ('/jwkczykcList/list', 'outsideid', {'bbcode': 9}),
}
DELETE = {
    1: ('/jcdzdc/deleteData', {'bbcode': 1, 'id_key': 'surveyid'}),
    2: ('/tb02/deleteData', {'bbcode': 2, 'id_key': 'baseid'}),
    6: ('/sghList/remove', {'bbcode': 6}),
    7: ('/zrzydc/deleteData', {'bbcode': 7, 'id_key': 'zrzyid'}),
    9: ('/jwkczykcList/remove', {'bbcode': 9}),
    11: ('/jcdzfb/deleteData', {'bbcode': 11, 'id_key': 'surveyid'}),
}


def cmd_list(a):
    s = session(a.cookie)
    if a.sheet == 10:
        sys.exit('附表10 是单位级单条记录，直接打开表单查看即可')
    path, key, extra = LIST[a.sheet]
    st = sheet_state(s, a, a.sheet)
    data = {'pageSize': 1000, 'pageNum': 1, 'year': a.year, 'tbtype': a.tbtype,
            'statusid': st['statusid'], 'dwcode': a.dwcode, **extra}
    r = s.post(f'{HOST}{path}', data=data, headers={'X-Requested-With': 'XMLHttpRequest'}, timeout=30)
    data_out = payload(r, '回读记录')
    rows = data_out.get('rows', [])
    total = data_out.get('total', len(rows))
    print(f'共 {total} 条' + ('' if total == len(rows) else f'（本次取回 {len(rows)} 条）'))
    for row in rows:
        print(f"  {key}={row.get(key)}  {row.get('xmname')}  bbstatus={row.get('bbstatus')}")


def cmd_delete(a):
    if not a.yes:
        sys.exit('删除会真正删掉数据，确认无误后加 --yes')
    s = session(a.cookie)
    path, extra = DELETE[a.sheet]
    id_key = extra.get('id_key', 'ids')
    fields = {k: v for k, v in extra.items() if k != 'id_key'}
    st = sheet_state(s, a, a.sheet)
    data = {id_key: a.record, 'year': a.year, 'tbtype': a.tbtype, 'statusid': st['statusid'],
            'dwcode': a.dwcode, **fields}
    r = s.post(f'{HOST}{path}', data=data, headers={'X-Requested-With': 'XMLHttpRequest'}, timeout=30)
    print('删除返回：', decode(r).strip() or '（空）')
    print('返回文本不可信，请用 list 回读确认')


def cmd_sheets(a):
    s = session(a.cookie)
    rows = sheet_list(s, a.year, a.tbtype)
    print(f"{'代码':<4}{'附表':<40}{'状态':<8}记录ID")
    for r in rows:
        print(f"{r['bbcode']:<4}{r['bbname'][:38]:<40}{str(r['bbstatus']):<8}{r['statusid']}")


# ---------- 字典刷新 ----------

def cmd_refresh(a):
    s = session(a.cookie)
    os.makedirs(DICTS, exist_ok=True)
    st = sheet_list(s, a.year, a.tbtype)

    def write(name, header, rows):
        with open(os.path.join(DICTS, name), 'w', newline='', encoding='utf-8-sig') as f:
            w = csv.writer(f)
            w.writerow(header)
            w.writerows(rows)
        print(f'{name}: {len(rows)} 条')

    row1 = next((r for r in st if str(r['bbcode']) == '1'), None)
    if not row1 or not row1.get('statusid'):
        sys.exit('该期次附表1 未开放，无法解析省份字典，先用已开放的期次')
    doc = html.fromstring(fetch_form(s, '/jcdzdc/jcdzdctb',
                                     {'bbcode': 1, 'year': a.year, 'tbtype': a.tbtype,
                                      'bbstatus': row1['bbstatus'], 'statusid': row1['statusid'],
                                      'dwcode': a.dwcode, 'btitle': '', 'dwlbcode': '0'}))
    prov = [(o.get('value'), o.text_content().strip())
            for o in doc.xpath('//select[@id="sssf"]//option') if o.get('value')]
    write('省份.csv', ['省码', '省份'], prov)

    rows = []
    for dl in ['01', '02', '03', '04', '05', '06', '07', '10']:
        for x in s.get(f'{HOST}/jcdzdc/xlOrBlcList', params={'gzlbCode': dl}, timeout=20).json():
            rows.append([x['supercode'], x['gzlbcode'], x['gzlbname']])
    write('附表1_小类.csv', ['大类码', '小类码', '名称'], rows)

    rows = []
    for x in read_dict('附表1_小类.csv'):
        for b in s.get(f'{HOST}/jcdzdc/xlOrBlcList', params={'gzlbCode': x['小类码']}, timeout=20).json():
            rows.append([b['supercode'], b['gzlbcode'], b['gzlbname'], b.get('gzlbtype', '')])
    write('附表1_比例尺.csv', ['小类码', '比例尺码', '比例尺名称', '类型'], rows)

    rows = []
    for dl in ['01', '02', '03', '04', '05']:
        for x in s.get(f'{HOST}/sgh/shgxlShow', params={'sghcode': dl}, timeout=20).json():
            rows.append([dl, x['sghcode'], x['sghname']])
    write('附表6_小类.csv', ['大类码', '小类码', '名称'], rows)

    rows = []
    for x in read_dict('附表6_小类.csv'):
        for b in s.get(f'{HOST}/sgh/shgblcShow', params={'sghcode': x['小类码']}, timeout=20).json():
            rows.append([b['sghcode'][:4], b['sghcode'], b['sghname']])
    write('附表6_比例尺.csv', ['小类码', '比例尺码', '比例尺名称'], rows)

    tree = s.get(f'{HOST}/dict/kzxxtreeData', timeout=30).json()
    write('矿种.csv', ['矿种码', '父级码', '矿种名称', '计量单位', 'dtype', 'mtype', 'xtype'],
          [[x.get('id'), x.get('pId'), x.get('name'), x.get('jlDw') or x.get('jdlw') or '',
            x.get('dtype') or '', x.get('mtype') or '', x.get('xtype') or ''] for x in tree])

    rows = []
    for typ, path, key in (('中央财政', '/dict/zyczlist', 'zyczcode'), ('地方财政', '/dict/dfczlist', 'dfczcode')):
        for x in s.post(f'{HOST}{path}', data={}, headers={'X-Requested-With': 'XMLHttpRequest'}, timeout=20).json()['rows']:
            rows.append([typ, x[key], x[key.replace('code', 'name')]])
    write('财政投入.csv', ['类型', '码', '名称'], rows)

    gj = s.get(f'{HOST}/jwkczykc/gjzdbq', timeout=30).json()['value']
    write('国家.csv', ['国家码', '国家名称', '简称'],
          [[x['concode'], x['conname'], x.get('bz', '')] for x in gj])


# ---------- CLI ----------

def main():
    default_cookie = os.path.join(ROOT, 'cache', 'cookie.json')
    common = argparse.ArgumentParser(add_help=False)
    common.add_argument('--cookie', default=argparse.SUPPRESS, help='会话文件路径')
    common.add_argument('--dwcode', default=argparse.SUPPRESS, help='单位码（环境变量 KCTB_DWCODE）')

    ap = argparse.ArgumentParser(description='全国地质勘查成果直报系统填报工具（只存草稿，不提交）')
    ap.add_argument('--cookie', default=argparse.SUPPRESS, help='会话文件路径')
    ap.add_argument('--dwcode', default=argparse.SUPPRESS, help='单位码（环境变量 KCTB_DWCODE）')
    sub = ap.add_subparsers(dest='cmd', required=True)

    p = sub.add_parser('login', parents=[common], help='登录并保存会话')
    p.add_argument('--user', help='账号（环境变量 KCTB_USER）')
    p.add_argument('--password', help='密码（环境变量 KCTB_PASSWORD）')
    p.add_argument('--ocr', help='识别验证码的命令，参数为图片路径，输出验证码')
    p.set_defaults(func=cmd_login)

    p = sub.add_parser('sheets', parents=[common], help='查看本期各附表开放状态')
    p.add_argument('--year', required=True)
    p.add_argument('--tbtype', required=True, help='0 半年报 / 1 年报 / 2 一季报 / 3 三季报')
    p.set_defaults(func=cmd_sheets)

    p = sub.add_parser('save', parents=[common], help='导入模板，默认 dry-run')
    p.add_argument('sheet', type=int, choices=[1, 2, 6, 7, 9, 10, 11], help='附表号（11 = 附表1-1）')
    p.add_argument('--xlsx', required=True)
    p.add_argument('--year', required=True)
    p.add_argument('--tbtype', required=True)
    p.add_argument('--apply', action='store_true', help='真正写入；不加则只做校验')
    p.add_argument('--project', help='只导入指定项目，默认全部')
    p.set_defaults(func=cmd_save)

    p = sub.add_parser('list', parents=[common], help='回读已保存记录')
    p.add_argument('sheet', type=int, choices=[1, 2, 6, 7, 9, 10, 11])
    p.add_argument('--year', required=True)
    p.add_argument('--tbtype', required=True)
    p.set_defaults(func=cmd_list)

    p = sub.add_parser('delete', parents=[common], help='删除记录（需 --yes）')
    p.add_argument('sheet', type=int, choices=[1, 2, 6, 7, 9, 11])
    p.add_argument('--year', required=True)
    p.add_argument('--tbtype', required=True)
    p.add_argument('--record', required=True, help='记录主键')
    p.add_argument('--yes', action='store_true')
    p.set_defaults(func=cmd_delete)

    p = sub.add_parser('refresh-dicts', parents=[common], help='从系统重新抓取码表')
    p.add_argument('--year', default='2026', help='打开表单用的年份，仅影响省份字典')
    p.add_argument('--tbtype', default='1')
    p.set_defaults(func=cmd_refresh)

    a = ap.parse_args()
    if not hasattr(a, 'cookie'):
        a.cookie = default_cookie
    if not hasattr(a, 'dwcode'):
        a.dwcode = os.environ.get('KCTB_DWCODE')
    if a.cmd in ('sheets', 'save', 'list', 'delete') and not a.dwcode:
        sys.exit('需要单位码：--dwcode 或环境变量 KCTB_DWCODE')
    a.func(a)


def cmd_save(a):
    s = session(a.cookie)
    st = sheet_state(s, a, a.sheet)
    if a.sheet == 10:
        save10(s, a, a.apply)
        return
    handler = {1: save1, 2: save2, 6: save6, 7: save7, 9: save9, 11: save11}[a.sheet]
    result = handler(s, a, st, a.apply)
    if a.apply and result and result['ok']:
        check_count(s, a, st, a.sheet, len(result['ok']))


def count_records(s, a, st):
    path, _key, extra = LIST[a.sheet]
    data = {'pageSize': 1, 'pageNum': 1, 'year': a.year, 'tbtype': a.tbtype,
            'statusid': st['statusid'], 'dwcode': a.dwcode, **extra}
    r = s.post(f'{HOST}{path}', data=data, headers={'X-Requested-With': 'XMLHttpRequest'}, timeout=30)
    out = payload(r, '回读条数')
    return out.get('total', 0), out.get('rows', [])


def check_count(s, a, st, sheet, submitted):
    """系统对同名项目静默去重，接口仍报成功；只能靠回读条数发现。"""
    total, rows = count_records(s, a, st)
    print(f'\n库内现有 {total} 条，本次提交 {submitted} 条')
    if total < submitted:
        missing = submitted - total
        names = [r.get('xmname') for r in rows if r.get('xmname')]
        print(f'⚠ 少 {missing} 条：可能是同名项目被系统静默去重（接口仍返回成功）')
        print('  请核对 Excel 里是否有完全重名的项目，或到系统里查看明细')


if __name__ == '__main__':
    main()
