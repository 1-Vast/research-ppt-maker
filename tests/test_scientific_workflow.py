"""Exercise the public specification, native PPTX objects and strict gates."""
import hashlib
import json
from pathlib import Path
import sys
import tempfile
import unittest
from zipfile import ZipFile

from PIL import Image
from pptx import Presentation
from pptx.util import Inches

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'scripts'))
from build_deck import Deck
from check_storyboard import audit
from scientific_spec import audit_spec, result_data
from slide_preservation import check_preservation


class ScientificWorkflow(unittest.TestCase):
    def setUp(self):
        self.path = ROOT / 'examples' / 'scientific-workflow' / 'spec.json'
        self.spec = json.loads(self.path.read_text(encoding='utf-8'))
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.folder = Path(temp.name)

    def test_example_builds_editable_scientific_pages(self):
        self.assertEqual(audit(self.spec), [])
        out = self.folder / 'example.pptx'
        Deck(self.spec, self.path.parent).build(out, strict_layout=True)
        prs = Presentation(out)
        self.assertEqual(len(prs.slides), 5)
        self.assertTrue(any(shape.has_text_frame and '增量函数' in shape.text for shape in prs.slides[0].shapes))
        self.assertGreaterEqual(sum(shape.shape_type == 9 for shape in prs.slides[1].shapes), 5)
        self.assertTrue(any(shape.has_text_frame and '继承' in shape.text for shape in prs.slides[2].shapes))
        chart = next(s.chart for s in prs.slides[3].shapes if s.has_chart)
        table = next(s.table for s in prs.slides[3].shapes if s.has_table)
        self.assertEqual(chart.value_axis.minimum_scale, 0)
        self.assertAlmostEqual(chart.series[0].values[0], (0.52013 + .48 + .51) / 3)
        self.assertEqual(table.cell(1, 1).text, '0.52013')
        self.assertEqual(table.cell(1, 2).text, '0.52019')
        self.assertTrue(table.cell(1, 1).text_frame.paragraphs[0].runs[0].font.bold)
        self.assertFalse(table.cell(1, 2).text_frame.paragraphs[0].runs[0].font.bold)
        with ZipFile(out) as package:
            self.assertTrue(any(name.endswith('.xlsx') for name in package.namelist()))

    def test_bad_checkpoint_symbol_and_derived_claim_fail(self):
        mutations = [
            (lambda spec: spec['research']['experiments'][0].update(checkpoint_id='other'), 'checkpoint differs'),
            (lambda spec: spec['slides'][0]['formula']['symbols'][0].update(id='ω'), 'does not appear'),
            (lambda spec: spec['research']['experiments'][0]['derived'][0].update(expected=2), 'expected 2'),
        ]
        for mutate, detail in mutations:
            with self.subTest(detail=detail):
                spec = json.loads(self.path.read_text(encoding='utf-8'))
                mutate(spec)
                with self.assertRaisesRegex(ValueError, detail):
                    audit_spec(spec, spec['slides'])
                self.assertTrue(any(p['code'] == 'invalid_scientific_spec' for p in audit(spec)))

    def test_project_and_paper_groups_can_share_root_slide_records(self):
        self.spec['scope'] = 'paper-plus-project'
        paper_slide = self.spec['slides'][0]
        paper_slide['purpose'] = 'mechanism'
        self.spec['papers'] = [dict(name='Example', paper_type='theory', role='primary',
                                   budget=1, slide_ids=[paper_slide['id']])]
        self.spec['project_slide_ids'] = [slide['id'] for slide in self.spec['slides'][1:]]
        self.assertEqual(audit(self.spec), [])
        self.spec['project_slide_ids'].pop()
        self.assertIn('unassigned_deck_slides', [p['code'] for p in audit(self.spec)])

    def test_target_distance_and_maximization(self):
        _, ratio, rank = self.spec['research']['experiments']
        self.assertEqual(result_data(ratio, 'ratio')[4], [{0}, {1}])
        self.assertEqual(result_data(rank, 'rank')[4], [{1}, {0}])
        ratio['aggregation'] = 'weighted'
        for row, weight in zip(ratio['results'], (3, 1)):
            row['weight'] = weight
        self.assertEqual(str(result_data(ratio, 'ratio')[5]['shared']), '46.75')

    def test_strict_layout_preserves_existing_output_on_failure(self):
        out = self.folder / 'saved.pptx'
        out.write_bytes(b'previous delivery')
        self.spec['slides'][0]['nodes'][0]['detail'] = '长文字' * 300
        with self.assertRaisesRegex(ValueError, 'Layout checks failed'):
            Deck(self.spec, self.path.parent).build(out, strict_layout=True)
        self.assertEqual(out.read_bytes(), b'previous delivery')


class StrictPreservation(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.folder = Path(temp.name)
        self.old = self.folder / 'original.pptx'
        self.new = self.folder / 'revised.pptx'
        prs = Presentation()
        for i in range(3):
            slide = prs.slides.add_slide(prs.slide_layouts[6])
            slide.shapes.add_textbox(Inches(1), Inches(1), Inches(3), Inches(1)).text = f'Page {i + 1}'
            slide.notes_slide.notes_text_frame.text = f'Notes {i + 1}'
        prs.save(self.old)

    def test_only_allowed_pages_may_change_including_notes(self):
        prs = Presentation(self.old)
        prs.slides[2].shapes[0].text = 'Authorized edit'
        prs.slides[2].notes_slide.notes_text_frame.text = 'Authorized notes'
        prs.save(self.new)
        self.assertTrue(check_preservation(self.old, self.new, {3})['passed'])
        prs.slides[0].notes_slide.notes_text_frame.text = 'Unexpected note'
        prs.save(self.new)
        issues = check_preservation(self.old, self.new, {3})['issues']
        self.assertEqual(issues[0]['baseline_page'], 1)
        self.assertTrue(any('notesSlide' in part for part in issues[0]['changed_parts']))

    def test_shared_theme_change_is_protected(self):
        with ZipFile(self.old) as before, ZipFile(self.new, 'w') as after:
            for name in before.namelist():
                data = before.read(name)
                if name == 'ppt/theme/theme1.xml':
                    data = data.replace(b'Office Theme', b'New Theme')
                after.writestr(name, data)
        report = check_preservation(self.old, self.new, {2, 3})
        self.assertFalse(report['passed'])
        self.assertIn('ppt/theme/theme1.xml', report['issues'][0]['changed_parts'])

    def test_insertion_requires_mapping_and_authorized_new_page(self):
        prs = Presentation(self.old)
        prs.slides.add_slide(prs.slide_layouts[6])
        ids = prs.slides._sldIdLst
        ids.insert(1, ids[-1])
        prs.save(self.new)
        with self.assertRaisesRegex(ValueError, 'explicit'):
            check_preservation(self.old, self.new, set())
        mapping = {1: 1, 2: 3, 3: 4}
        with self.assertRaisesRegex(ValueError, 'inserted'):
            check_preservation(self.old, self.new, set(), mapping=mapping)
        self.assertTrue(check_preservation(self.old, self.new, set(), mapping=mapping, added={2})['passed'])

    def test_pixel_comparison_uses_matching_deck_manifests(self):
        self.new.write_bytes(self.old.read_bytes())
        renders = [self.folder / 'before', self.folder / 'after']
        for folder in renders:
            folder.mkdir()
            files = [f'slide-{i:03d}.png' for i in range(1, 4)]
            for file in files:
                Image.new('RGB', (20, 10), 'white').save(folder / file)
            manifest = dict(sha256=hashlib.sha256(self.old.read_bytes()).hexdigest(),
                            renderer='test', expected_slides=3, rendered_slides=3, images=files)
            (folder / 'render_manifest.json').write_text(json.dumps(manifest), encoding='utf-8')
        self.assertTrue(check_preservation(self.old, self.new, {3}, renders=renders)['passed'])
        Image.new('RGB', (20, 10), 'black').save(renders[1] / 'slide-001.png')
        report = check_preservation(self.old, self.new, {3}, renders=renders)
        self.assertEqual(report['issues'][0]['changed_parts'], ['rendered pixels'])


if __name__ == '__main__':
    unittest.main()
