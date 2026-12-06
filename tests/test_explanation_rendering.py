"""Regression cases for scientifically meaningful information in the delivered slide."""
import json
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

from pptx import Presentation

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'scripts'))
from build_deck import Deck, Fonts, find_font_file
from check_storyboard import audit


class ExplanationRendering(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.folder = Path(temp.name)
        self.spec_path = ROOT / 'examples/scientific-workflow/spec.json'
        self.spec = json.loads(self.spec_path.read_text(encoding='utf-8'))

    def build(self, spec, name='deck.pptx'):
        output = self.folder / name
        Deck(spec, self.spec_path.parent).build(output, strict_layout=True)
        return Presentation(output)

    def test_tasks_training_and_experiments_reach_editable_slides(self):
        path = ROOT / 'examples/teaching-workflow/spec.json'
        spec = json.loads(path.read_text(encoding='utf-8'))
        self.assertEqual(audit(spec), [])
        prs = self.build(spec)
        self.assertEqual(len(prs.slides), 6)
        text = ['\n'.join(s.text for s in page.shapes if s.has_text_frame) for page in prs.slides]
        self.assertIn('共享状态转移', text[0])
        self.assertIn('预测单位', text[1])
        self.assertIn('同组成员对', text[1])
        self.assertIn('连续量读出 D(s)', text[1])
        self.assertIn('输出含义', text[1])
        self.assertNotIn('结论范围', text[1])
        self.assertIn('与当前状态拼接后输入转移函数', text[2])
        self.assertIn('第二步读取第一步预测，不能读取真值', text[3])
        self.assertIn('两步误差均回传', text[3])
        self.assertIn('与实测终点比较', text[4])
        self.assertIn('接近实测', text[5])
        self.assertTrue(any(s.has_table for s in prs.slides[5].shapes))

    def test_tiny_differences_keep_source_precision_in_table(self):
        self.spec['slides'][3]['panels'][1]['precision'] = 3
        prs = self.build(self.spec)
        table = next(s.table for s in prs.slides[3].shapes if s.has_table)
        self.assertEqual(table.cell(1, 1).text, '0.52013')
        self.assertEqual(table.cell(1, 2).text, '0.52019')

    def test_target_rounding_cannot_reverse_distance_ranking(self):
        ratio = self.spec['research']['experiments'][1]
        ratio['results'] = [dict(id='A', values=dict(shared='42.06', baseline='46.0'), target='44.045')]
        self.spec['slides'][4]['panels'] = [dict(experiment_id='ratio', view='table', precision=1)]
        prs = self.build(self.spec)
        table = next(s.table for s in prs.slides[4].shapes if s.has_table)
        self.assertEqual([table.cell(1, col).text for col in (1, 2, 3)], ['42.060', '46.000', '44.045'])
        self.assertFalse(table.cell(1, 1).text_frame.paragraphs[0].runs[0].font.bold)
        self.assertTrue(table.cell(1, 2).text_frame.paragraphs[0].runs[0].font.bold)

    def test_skip_connection_cannot_disappear_behind_node(self):
        page = self.spec['slides'][0]
        page['nodes'] = [node for node in page['nodes'] if node['id'] in ('input', 'delta', 'out')]
        for node in page['nodes']:
            node['row'] = 0
        page['edges'] = [dict(**{'from': a, 'to': b, 'kind': 'flow'})
                         for a, b in [('input', 'delta'), ('delta', 'out'), ('input', 'out')]]
        output = self.folder / 'saved.pptx'
        output.write_bytes(b'existing approved deck')
        with self.assertRaisesRegex(ValueError, 'crosses node delta'):
            Deck(self.spec, self.spec_path.parent).build(output, strict_layout=True)
        self.assertEqual(output.read_bytes(), b'existing approved deck')

    def test_opposite_feedback_arrows_need_a_visible_route(self):
        self.spec['slides'][0]['edges'].append(dict(**{'from': 'delta', 'to': 'input', 'kind': 'feedback'}))
        with self.assertRaisesRegex(ValueError, 'overlaps an opposite arrow'):
            self.build(self.spec)

    def test_flow_and_supervision_cannot_hide_on_identical_route(self):
        self.spec['slides'][0]['edges'].append(dict(**{'from': 'input', 'to': 'delta', 'kind': 'supervision'}))
        with self.assertRaisesRegex(ValueError, 'shares the complete route'):
            self.build(self.spec)

    def test_negative_bar_metrics_must_use_verified_signed_view(self):
        experiment = self.spec['research']['experiments'][0]
        experiment['metric'] = dict(name='Log likelihood', direction='maximize')
        experiment['results'] = [dict(id='A', values=dict(shared=-1, baseline=-2))]
        experiment['derived'] = []
        with self.assertRaisesRegex(ValueError, 'nonnegative values only'):
            self.build(self.spec)

    def test_negative_values_are_preserved_in_native_table(self):
        experiment = self.spec['research']['experiments'][0]
        experiment['metric'] = dict(name='Log likelihood', direction='maximize')
        experiment['results'] = [dict(id='A', values=dict(shared=-1, baseline=-2))]
        experiment['derived'] = []
        self.spec['slides'][3]['panels'] = [dict(experiment_id='rollout', view='table')]
        prs = self.build(self.spec)
        table = next(s.table for s in prs.slides[3].shapes if s.has_table)
        self.assertEqual(table.cell(1, 1).text, '-1.000')
        self.assertEqual(table.cell(1, 2).text, '-2.000')

    def test_actual_table_cell_extent_is_checked(self):
        deck = Deck(self.spec, self.spec_path.parent)
        slide = deck.new_slide()
        deck._table(slide, dict(columns=['样本', '过长的实验条件名称'], rows=[['A', '1']],
                                widths=[1, 1]), 1, 1, 2, 0.35)
        self.assertTrue(any('table cell (0, 1)' in warning for warning in deck.warnings))

    def test_explicit_text_height_and_footer_overflow_are_checked(self):
        deck = Deck(self.spec, self.spec_path.parent)
        slide = deck.new_slide()
        deck.text(slide, 1, 1, 2, '说明文字' * 40, 14, h=0.1)
        self.assertTrue(any('clips measured text' in warning for warning in deck.warnings))
        self.spec['slides'][0]['source'] = '这是不可读的过长来源' * 200
        with self.assertRaisesRegex(ValueError, 'source footer'):
            self.build(self.spec)

    def test_missing_measurement_fonts_cannot_pass_strict_layout(self):
        with patch('build_deck.find_font_file', return_value=None):
            with self.assertRaisesRegex(ValueError, 'font files unavailable for measurement'):
                self.build(self.spec)

    def test_font_discovery_in_nested_linux_style_directory(self):
        font = self.folder / 'opentype' / 'noto' / 'example.ttc'
        font.parent.mkdir(parents=True)
        font.write_bytes(b'lookup-only fixture')
        find_font_file.cache_clear()
        self.addCleanup(find_font_file.cache_clear)
        with patch('build_deck.FONT_DIRS', [self.folder]):
            self.assertEqual(find_font_file('example.ttc'), font)


if __name__ == '__main__':
    unittest.main()
