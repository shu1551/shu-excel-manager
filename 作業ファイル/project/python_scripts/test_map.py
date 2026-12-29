"""turbo-map（秋田県の色ぬり地図）の試験。Excel は使わない"""
import os

import vbam_analysis as va
import vbam_map as vm


def _roles(*cols):
    return [{'h': h, 'role': r, 'offset': i} for i, (h, r) in enumerate(cols)]


def test_plan_finds_city_and_year():
    roles = _roles(('市町村', 'dim'), ('年度', 'num'), ('件数', 'num'))
    shape = {'values': {0: ['秋田市', '美郷町', '合計'], 1: [2024, 2025], 2: [1, 2]}}
    plan, why = vm.map_plan(shape, roles)
    assert why is None
    assert plan == {'name': '市町村', 'year': '年度', 'nums': ['件数']}


def test_plan_rejects_other_tables():
    plan, why = vm.map_plan({'values': {0: ['東京', '大阪'], 1: [1, 2]}}, _roles(('支店', 'dim'), ('件数', 'num')))
    assert plan is None and '市町村' in why


def test_map_data_has_every_city():
    text = open(os.path.join(va.PARTS_DIR, 'akita_map.js'), encoding='utf-8').read()
    assert all(f'"name":"{n}"' in text for n in vm.AKITA)
    assert '国土交通省' in text


def test_module_checks_map_part():
    assert vm._PARTS_LINE in va._VBA
