"""turbo-map: 市町村の表から「秋田県の色ぬり地図」（VBA ターボの画面）を作る。

画面は turbo_parts/map.html の 1 枚、市町村の形は turbo_parts/akita_map.js（国土数値情報を加工）。表の読み書きは分析画面のマクロと同じ物を使う。
"""
import json
import time
from pathlib import Path

import vbam_analysis as va

PART_FILES = ('akita_map.js', 'echarts.min.js', 'tabulator.min.js', 'tabulator_simple.min.css', 'LICENSES.txt')
SCREEN_FOLDER = '地図画面'
_MARK = "' 秋田県の色ぬり地図（秀エクセルマネージャー turbo-map が作成）"
AKITA = ('秋田市', '能代市', '横手市', '大館市', '男鹿市', '湯沢市', '鹿角市', '由利本荘市', '潟上市', '大仙市', '北秋田市', 'にかほ市', '仙北市',
         '小坂町', '上小阿仁村', '藤里町', '三種町', '八峰町', '五城目町', '八郎潟町', '井川町', '大潟村', '美郷町', '羽後町', '東成瀬村')
_PARTS_LINE = '"echarts.min.js", "tabulator.min.js", "tabulator_simple.min.css"'


def map_plan(shape, roles):
    """市町村の列・年の列を見つける → (設定, だめな訳)"""
    best, hit = None, 0.0
    for c in roles:
        vals = [va._text(v) for v in shape['values'].get(c['offset']) or []]
        vals = [v for v in vals if v and v not in ('合計', '小計', '総計', '計')]
        rate = sum(v in AKITA for v in vals) / len(vals) if vals else 0.0
        if rate > hit:
            best, hit = c, rate
    if best is None or hit < 0.6:
        return None, '秋田県の市町村名（秋田市・美郷町など）が並ぶ列がありません'
    year = next((c for c in roles if c['h'] in ('年', '年度') and c is not best), None)
    nums = [c['h'] for c in roles if c['role'] == 'num' and c is not best and c is not year]
    if not nums:
        return None, '色に使える数の列がありません'
    return {'name': best['h'], 'year': year['h'] if year else None, 'nums': nums}, None


def map_html(plan):
    html = Path(va.PARTS_DIR, 'map.html').read_text(encoding='utf-8')
    return html.replace('/*CONFIG*/{}/*CEND*/', json.dumps(plan, ensure_ascii=False).replace('</', '<\\/'))


def map_names(base):
    from vbam_turbo import turbo_ident
    ident = turbo_ident(base, '表')
    return f'TM_{ident}'[:31], f'{ident}を地図で開く', f'{ident}の地図窓口'


def map_module(shape, base, where, html_file):
    """地図を開くマクロと受け口のモジュール（CRLF）。確かめる部品の名前だけ地図用に替える"""
    src = va._VBA.replace(_PARTS_LINE, _PARTS_LINE + ', "akita_map.js"')
    return va.fill_module(src, shape, map_names(base), where, SCREEN_FOLDER, html_file, base + ' の地図', _MARK)


def cmd_turbo_map(args):
    """市町村の表から秋田県の色ぬり地図を作る: turbo-map [テーブル名|範囲|シート!範囲] [--name 名前] [--button] [--overwrite] [--png]"""
    t0 = time.time()
    got = va.open_table_for_screen(args, ('map.html', *PART_FILES), SCREEN_FOLDER)
    if got is None:
        return False
    xl, wb, where, folder, shape = got
    plan, why = map_plan(shape, va.column_roles(shape))
    if why:
        print(f'エラー: {why}')
        return False
    base = str(getattr(args, 'name', None) or shape['table'] or shape['sheet'])
    names = map_names(base)
    spot = va.install_screen(args, wb, shape, base, names, _MARK, '地図画面', folder, PART_FILES, map_html(plan),
                             lambda html_file: map_module(shape, base, where, html_file), '地図で見る')
    if spot is None:
        return False
    print(f'===== turbo-map: {base} → 秋田県の色ぬり地図（{time.time() - t0:.1f} 秒）=====')
    notes = [f'市町村の列 {plan["name"]}' + (f' ／ 年の列 {plan["year"]}' if plan['year'] else '') + ' ／ 色に使える列: ' + '・'.join(plan['nums'])]
    return va.close_report(args, xl, wb, shape, names, folder, spot, notes, '画面で直した数は')
