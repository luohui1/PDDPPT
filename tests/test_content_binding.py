"""Content identity and capacity tests for the automatic template path."""
from openppt.rewriter.semantic_autobinder import _build_slide_rewrite_entries as bind


def layout(n, page=2):
    slots = [
        dict(slot_id=f'{role}{i}', role_hint=role, box_pt=[140*i, 180+row*40, 120, 36],
             budget_u=[1, 32], text='donor')
        for row, role in enumerate(('card_title', 'card_body', 'kpi_value'))
        for i in range(n)
    ]
    return {'slide': page, 'slots': slots}


def test_missing_field_does_not_reassign_other_features():
    for n in range(2, 7):
        for missing in range(n):
            for field, role in [('body', 'card_body'), ('metric', 'kpi_value')]:
                units = [dict(title=f'feature{i}', body=f'desc{i}', metric=f'{i}%') for i in range(n)]
                del units[missing][field]
                result = bind(layout(n), {'units': units}, {}, 4, {})
                for i, u in enumerate(units):
                    assert result['slots'].get(f'{role}{i}', '') == u.get(field, '')
                    assert result['slots'][f'card_title{i}'] == u['title']
                assert f'{role}{missing}' in result.get('hide_slots', [])


def test_underfilled_layout_cannot_invent_metrics_or_repeat_cards():
    result = bind(layout(4), {'units': [{'title': 'A'}, {'title': 'B', 'metric': 0}]}, {}, 4, {})
    assert sorted(v for v in result['slots'].values() if v) == ['0', 'A', 'B']
    assert set(result['slots']) | set(result['hide_slots']) == {s['slot_id'] for s in layout(4)['slots']}


def test_assets_follow_owner_when_input_order_changes():
    contract = layout(3)
    contract['replaceable_pics'] = [dict(pic_idx=i, role='content_photo', box_pt=[140*i, 300, 120, 80]) for i in [2, 0, 1]]
    items = [{'title': 'Pay', 'screenshot': 'pay.png'}, {'title': 'Cart'}, {'title': 'Find', 'screenshot': 'find.png'}]
    result = bind(contract, {'units': items}, {}, 4, {'all': ['unrelated.png']})
    assert {k: v['src'] for k, v in result['pics'].items()} == {'0': 'pay.png', '2': 'find.png'}
    assert result['hide_pics'] == [1]


def test_empty_or_surplus_chart_is_removed():
    contract = dict(layout(0), charts=[{'chart_idx': 0}, {'chart_idx': 1}])
    assert bind(contract, {}, {}, 4, {})['hide_charts'] == [0, 1]
    chart = {'categories': ['Jan'], 'series': [{'name': 'Orders', 'values': [23]}]}
    result = bind(contract, {'chart': chart}, {}, 4, {})
    assert list(result['charts']) == ['0']
    assert result['hide_charts'] == [1]


def test_export_removes_donor_frames_and_workbook(tmp_path):
    import zipfile
    from pptx import Presentation
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE
    from pptx.util import Inches
    from openppt.rewriter import extract_slot_contract, rewrite_deck_in_place
    from openppt.ooxml.package import Package

    prs = Presentation()
    page = prs.slides.add_slide(prs.slide_layouts[6])
    data = CategoryChartData()
    data.categories = ['old-category']
    data.add_series('old-data', [1942])
    box = (Inches(1), Inches(1), Inches(3), Inches(2))
    page.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, *box, data)
    page.shapes.add_table(2, 2, *box).table.cell(0, 0).text = 'old-table'
    source, output = tmp_path / 'source.pptx', tmp_path / 'output.pptx'
    prs.save(source)
    contract = extract_slot_contract(source)
    result = bind(contract['slides'][0], {}, {}, 1, {})
    rewrite_deck_in_place(source, {'slides': {'1': result}}, output)
    assert Package(output.read_bytes()).validate() == []
    with zipfile.ZipFile(output) as zf:
        assert not any(p.startswith(('ppt/charts/', 'ppt/embeddings/')) for p in zf.namelist())
        assert b'old-table' not in zf.read('ppt/slides/slide1.xml')


def test_capacity_preserves_order_and_identity(tmp_path, monkeypatch):
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from openppt.rewriter import semantic_autobinder as binder
    from openppt.engines.composer import build_deck
    from openppt.ooxml.package import Package

    template = tmp_path / 'donor.pptx'
    prs = Presentation()
    for i in range(3):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        def label(x, y, value, pt):
            tf = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(3), Inches(.4)).text_frame
            tf.text = value
            tf.paragraphs[0].runs[0].font.size = Pt(pt)
        label(.5, .3, 'Page title', 30)
        if i == 1:
            for x in [1, 5]:
                label(x, 2, 'Card', 18)
                label(x, 3, 'Original template body with enough letters to classify as body text', 14)
                label(x, 4, '42%', 20)
    prs.save(template)
    recipe = {'anchor_pptx': str(template), 'sequence': [{'src': str(template), 'slide': i} for i in (1, 2, 3)]}
    monkeypatch.setattr(binder, 'plan_scientific_deck', lambda *a, **kw: {'anchor_deck': {'name': 'test'}})
    monkeypatch.setattr(binder, 'materialize_scientific_plan', lambda plan, **kw: recipe)
    units = [dict(title=f'Item{i}', body=f'Step{i}', metric=f'{i}%') for i in range(5)]
    del units[1]['body']
    del units[3]['metric']
    brief = {'topic': 'Checkout', 'slides': [dict(archetype='cover', title='Start'),
             dict(archetype='bento_cards', title='Features', units=units), dict(archetype='closing', title='End')]}
    output = tmp_path / 'result.pptx'
    data, report = build_deck(brief, output)
    assert report['engine'] == 'template_v3'
    assert report['audit']['unplaced'] == []
    assert report['slide_count'] == 5
    assert Package(data).validate() == []
    pages = [[s.text for s in sl.shapes if s.has_text_frame] for sl in Presentation(output).slides]
    assert [[t for t in page if t.startswith('Item')] for page in pages[1:-1]] == [
        ['Item0', 'Item1'], ['Item2', 'Item3'], ['Item4']]
    for i, unit in enumerate(units):
        for value in unit.values():
            assert pages[1 + i // 2].count(value) == 1
    assert '42%' not in str(pages)
