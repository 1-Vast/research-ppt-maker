"""Keep scientific encodings understandable in the actual editable slide."""
from pathlib import Path
import sys
import tempfile
import unittest

from pptx import Presentation
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.oxml.ns import qn
from pptx.util import Inches

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'scripts'))
from build_deck import Deck, BOTTOM, W, MX
from scientific_spec import audit_spec


def fixture():
    """A small synthetic graph with distinct flow, supervision and state reuse."""
    nodes = [
        dict(id='x', label='起点观测', row=0, col=0, kind='input'),
        dict(id='model', label='状态计算', row=0, col=1),
        dict(id='prediction', label='终点预测', row=0, col=2, kind='output'),
        dict(id='target', label='真实终点', row=1, col=1, kind='input'),
        dict(id='next', label='下一步输入', row=1, col=2, kind='input'),
    ]
    edges = [
        {'from': 'x', 'to': 'model'},
        {'from': 'model', 'to': 'prediction'},
        {'from': 'target', 'to': 'model', 'kind': 'supervision'},
        {'from': 'prediction', 'to': 'next', 'kind': 'feedback'},
    ]
    return dict(lang='zh', research=dict(evidence=[dict(id='synthetic', source='合成图例测试')]),
                slides=[dict(id='graph', layout='architecture', title='观测、监督与预测复用各有不同作用',
                             science=dict(question='不同关系如何区分？',
                                          takeaway='前向计算产生预测；真实终点提供监督；预测可成为下一步输入。',
                                          evidence_ids=['synthetic']),
                             nodes=nodes, edges=edges)])


def text_shape(slide, label):
    return next(shape for shape in slide.shapes if shape.has_text_frame and shape.text == label)


def arrows(slide):
    return [shape for shape in slide.shapes
            if shape._element.tag == qn('p:cxnSp')
            and shape._element.xpath('.//a:tailEnd[@type="triangle"]')]


class FigureLegends(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.folder = Path(temporary.name)

    def build(self, spec):
        out = self.folder / 'figure.pptx'
        Deck(spec, self.folder).build(out, strict_layout=True)
        return Presentation(out)

    def test_invalid_legend_contracts_are_not_silently_ignored(self):
        cases = [(None, 'must be an object'), ([], 'must be an object'),
                 ({'gradient': '梯度'}, 'unknown legend encoding'),
                 ({'flow': ''}, 'nonempty text'), ({'input': '  '}, 'nonempty text'),
                 ({'flow': True}, 'nonempty text')]
        for labels, message in cases:
            with self.subTest(labels=labels):
                spec = fixture()
                spec['slides'][0]['legend_labels'] = labels
                with self.assertRaisesRegex(ValueError, message):
                    audit_spec(spec, spec['slides'])
        spec = fixture()
        spec['slides'][0]['edges'].pop()
        spec['slides'][0]['nodes'].pop()
        spec['slides'][0]['legend_labels'] = {'feedback': '未来状态回到输入'}
        with self.assertRaisesRegex(ValueError, 'not used in this diagram'):
            audit_spec(spec, spec['slides'])

    def test_default_kinds_and_partial_custom_labels_validate(self):
        spec = fixture()
        spec['slides'][0]['legend_labels'] = {'flow': '计算数据传递', 'operation': '共享状态函数'}
        audit_spec(spec, spec['slides'])
        slide = self.build(spec).slides[0]
        for label in ('计算数据传递', '共享状态函数', '输入', '输出', '训练监督', '状态反馈'):
            self.assertIsNotNone(text_shape(slide, label))

    def test_legend_samples_match_actual_lines_and_node_roles(self):
        slide = self.build(fixture()).slides[0]
        expected = {'数据流': None, '训练监督': MSO_LINE_DASH_STYLE.DASH,
                    '状态反馈': MSO_LINE_DASH_STYLE.DASH_DOT}
        legend_top = min(text_shape(slide, label).top for label in expected)
        samples = []
        for label, dash in expected.items():
            caption = text_shape(slide, label)
            candidates = [shape for shape in arrows(slide)
                          if shape.left < caption.left
                          and 0 <= caption.left - shape.left - shape.width <= Inches(0.15)
                          and caption.top <= shape.top <= caption.top + caption.height]
            self.assertEqual(len(candidates), 1, label)
            sample = candidates[0]
            samples.append(sample)
            self.assertGreaterEqual(sample.width, Inches(0.45))
            self.assertEqual(sample.line.dash_style, dash)
            actual = [shape for shape in arrows(slide) if shape.top < legend_top
                      and shape.line.dash_style == dash]
            self.assertTrue(actual, label)
            for edge in actual:
                self.assertEqual(edge.line.color.rgb, sample.line.color.rgb)
                self.assertEqual(edge.line.width, sample.line.width)
        self.assertEqual(len({(str(s.line.color.rgb), s.line.dash_style) for s in samples}), 3)

        # Color-role chips must reuse the fills of real graph nodes, with editable names.
        for label, expected_fill in (('输入', 'FFFFFF'), ('计算模块', 'F0EEE6'), ('输出', 'F6E7DE')):
            caption = text_shape(slide, label)
            fills = [shape for shape in slide.shapes if shape._element.tag == qn('p:sp')
                     and shape.fill.type == 1
                     and str(shape.fill.fore_color.rgb) == expected_fill]
            self.assertTrue(any(s.top < legend_top and s.height > Inches(0.5) for s in fills), label)
            self.assertTrue(any(s.left < caption.left and s.height < Inches(0.35)
                                and caption.top <= s.top <= caption.top + caption.height for s in fills), label)

    def test_long_labels_wrap_and_keep_their_swatches_on_the_page(self):
        spec = fixture()
        labels = dict(flow='起点状态与动作向量进入计算模块', supervision='真实终点只用于计算训练误差',
                      feedback='预测终点进入下一次状态更新', input='已知观测与训练监督所需的数据',
                      operation='根据输入计算预测状态的模块', output='模型计算得到的终点状态预测')
        spec['slides'][0]['legend_labels'] = labels
        slide = self.build(spec).slides[0]
        captions = [text_shape(slide, label) for label in labels.values()]
        self.assertGreater(len({shape.top for shape in captions}), 1)
        for caption in captions:
            self.assertGreaterEqual(caption.left, Inches(MX))
            self.assertLessEqual(caption.left + caption.width, Inches(W - MX) + 1)
            self.assertLessEqual(caption.top + caption.height, Inches(BOTTOM) + 1)
        for i, a in enumerate(captions):
            for b in captions[i + 1:]:
                overlap_x = min(a.left + a.width, b.left + b.width) - max(a.left, b.left)
                overlap_y = min(a.top + a.height, b.top + b.height) - max(a.top, b.top)
                self.assertFalse(overlap_x > 0 and overlap_y > 0)

    def test_oversized_legend_fails_before_overwriting_an_approved_file(self):
        spec = fixture()
        spec['slides'][0]['legend_labels'] = {'flow': '过长的关系说明' * 150}
        out = self.folder / 'approved.pptx'
        out.write_bytes(b'approved presentation')
        with self.assertRaises(ValueError):
            Deck(spec, self.folder).build(out, strict_layout=True)
        self.assertEqual(out.read_bytes(), b'approved presentation')

    def test_chart_category_names_and_highlight_must_identify_real_values(self):
        valid = dict(categories=['模型', '基线'], values=[0.8, 0.7], series='准确率')
        for update in (dict(values=[0.8]), dict(categories=['模型', '模型']),
                       dict(categories=['模型', '']), dict(highlight='不存在的方法')):
            with self.subTest(update=update):
                deck = Deck(fixture(), self.folder)
                with self.assertRaises(ValueError):
                    deck._chart(deck.new_slide(), dict(valid, **update), 1, 2, 6, 3)

    def test_chart_data_must_be_finite_numbers(self):
        for value in (True, float('nan'), float('inf'), float('-inf')):
            with self.subTest(value=value):
                deck = Deck(fixture(), self.folder)
                with self.assertRaises(ValueError):
                    deck._chart(deck.new_slide(), dict(categories=['模型'], values=[value], series='分数'),
                                1, 2, 6, 3)

    def test_hidden_bar_axis_cannot_exaggerate_small_differences(self):
        for values in ([0.8, 0.7], [0, 0]):
            with self.subTest(values=values):
                deck = Deck(fixture(), self.folder)
                deck._chart(deck.new_slide(), dict(categories=['模型', '基线'], values=values,
                                                   series='AUROC ↑'), 1, 2, 6, 3)
                out = self.folder / 'bars.pptx'
                deck.prs.save(out)
                slide = Presentation(out).slides[0]
                chart = next(shape.chart for shape in slide.shapes if shape.has_chart)
                self.assertEqual(chart.value_axis.minimum_scale, 0)
                self.assertGreater(chart.value_axis.maximum_scale, max(values))
        deck = Deck(fixture(), self.folder)
        with self.assertRaisesRegex(ValueError, 'zero origin'):
            deck._chart(deck.new_slide(), dict(categories=['模型', '基线'], values=[0.8, 0.7],
                                               zero_origin=False), 1, 2, 6, 3)

    def test_metric_is_visible_without_repeating_a_single_series_legend(self):
        for field in ('series', 'metric_label'):
            with self.subTest(field=field):
                deck = Deck(fixture(), self.folder)
                slide = deck.new_slide()
                deck._chart(slide, dict(categories=['模型', '基线'], values=[0.8, 0.7],
                                        **{field: 'AUROC ↑'}), 1, 2, 6, 3)
                self.assertIsNotNone(text_shape(slide, 'AUROC ↑'))
                chart = next(shape.chart for shape in slide.shapes if shape.has_chart)
                self.assertFalse(chart.has_legend)


if __name__ == '__main__':
    unittest.main()
