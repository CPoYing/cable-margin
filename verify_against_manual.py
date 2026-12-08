"""逐格比對:用分析檔原本的分類跑工具,三個產出分頁所有數字對原表。"""
import sys, re, math
sys.path.insert(0, __import__('os').path.dirname(__import__('os').path.abspath(__file__)))
sys.stdout.reconfigure(encoding='utf-8')
import io
import pandas as pd, openpyxl
import engine as E

ANA = sys.argv[1] if len(sys.argv) > 1 else r'民電業務部1~10月 分析.xlsx'

# --- 用分析檔明細 + 原本的分類(逐列)產生報表
xl = pd.ExcelFile(ANA, engine='openpyxl')
raw = pd.read_excel(xl, sheet_name='115 1~10 明細', header=None)
headers = [("" if pd.isna(h) else str(h)) for h in raw.iloc[0].tolist()]
rows = raw.iloc[1:].reset_index(drop=True)
idx = E._find_header_idx(headers)
rows = rows[rows[idx['成品料號']].notna()].reset_index(drop=True)
d = E.Detail('115', headers, rows, idx)
df = E.frame(d)
for k in ['產品群', '產品群細項', '線徑']:
    df[k] = rows[idx[k]].fillna('').astype(str).str.strip().values
df['品名'] = df['品名'].astype(str).str.strip()
df['原品名'] = df['品名']
out = E.build_workbook(d, df, 0.10, 'x')

mine = openpyxl.load_workbook(io.BytesIO(out), data_only=True)   # 工具寫入的值(=公式結果)
orig = openpyxl.load_workbook(ANA, read_only=True, data_only=True)

GROUPS = set(E.GROUP_ORDER)
SUBS = set(df['產品群細項'])
SIZE = re.compile(r'^[\d.]+(MM2|MM|MCM|AWG|mm²|mm)$')


def rows_of(ws, first, ncol, label_col=0):
    out = []
    for r in ws.iter_rows(min_row=first, max_col=ncol, values_only=True):
        if r[label_col] is None:
            continue
        out.append(list(r))
    return out


def keyed(rs, total_label='總計'):
    """把列轉成「路徑」鍵:產品群/細項/線徑/品名。"""
    res, g, s, z = {}, None, None, None
    for r in rs:
        lab = str(r[0]).strip()
        if lab == total_label:
            k = ('總計',)
        elif lab in GROUPS:
            g, s, z = lab, None, None
            k = (g,)
        elif lab in SUBS and lab not in GROUPS:
            s, z = lab, None
            k = (g, s)
        elif SIZE.match(lab):
            z = lab
            k = (g, s, z)
        else:
            k = (g, s, z, lab)
        res[k] = r
    return res


def num(v):
    if v is None or v == '':
        return None
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def close(a, b):
    if a is None and b is None:
        return True
    if a is None or b is None:
        # 原表無長約時 #DIV/0! 或空白 → 視為一致
        return (a or 0) == 0 or (b or 0) == 0
    return math.isclose(a, b, rel_tol=1e-9, abs_tol=1e-6)


def compare(sheet, o_first, m_first, ncol, skip_cols=()):
    o = keyed(rows_of(orig[sheet], o_first, ncol))
    m = keyed(rows_of(mine[sheet], m_first, ncol))
    cells = diffs = 0
    examples = []
    miss = [k for k in o if k not in m]
    extra = [k for k in m if k not in o]
    for k, orow in o.items():
        if k not in m:
            continue
        mrow = m[k]
        for c in range(1, ncol):
            if c in skip_cols:
                continue
            a, b = num(orow[c]), num(mrow[c])
            if isinstance(orow[c], str) and orow[c].startswith('#'):
                a = None
            cells += 1
            if not close(a, b):
                diffs += 1
                if len(examples) < 8:
                    examples.append((k, openpyxl.utils.get_column_letter(c + 1), orow[c], mrow[c]))
    print(f'【{sheet}】比對 {len(o)} 列、{cells:,} 格 → 不一致 {diffs} 格;原表有我沒有 {len(miss)} 列、我有原表沒有 {len(extra)} 列')
    for e in examples:
        print('   ', e)
    for k in miss[:5]:
        print('    缺:', k)
    for k in extra[:5]:
        print('    多:', k)


compare('各線種細項', 3, 3, 28)
compare('線種整理', 3, 3, 27)
compare('銷售平均表', 3, 5, 17)
