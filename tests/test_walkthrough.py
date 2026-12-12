"""Exercise a worked explanation in the saved presentation and its notes."""

import json
from pathlib import Path
import sys
import tempfile
import unittest

from pptx import Presentation

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'scripts'))
from build_deck import Deck
from check_storyboard import audit
from scientific_spec import first_change


class WalkthroughTests(unittest.TestCase):
    def setUp(self):
        self.example = ROOT / 'examples/masked-pooling/spec.json'
        self.spec = json.loads(self.example.read_text(encoding='utf-8'))
        self.page = self.spec['slides'][1]

    def render(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        output = Path(folder.name) / 'talk.pptx'
        Deck(self.spec, self.example.parent).build(output, strict_layout=True)
        return Presentation(output)

    def test_visible_path_matches_notes_and_chart(self):
        self.assertEqual(audit(self.spec), [])
        ppt = self.render()
        for slide, sd in zip(ppt.slides, self.spec['slides'], strict=True):
            text = ' '.join(s.text for s in slide.shapes if s.has_text_frame)
            self.assertEqual(slide.notes_slide.notes_text_frame.text, sd['speaker_notes'])
            self.assertNotIn(sd['speaker_notes'], text)
            if sd['layout'] == 'walkthrough':
                for step in sd['steps']:
                    for key in ('name', 'left', 'right', 'why'):
                        self.assertIn(step[key], text)
                self.assertIn(sd['science']['takeaway'].replace('**', ''), text)
                self.assertIn(sd['given'], text)
        chart = next(s.chart for s in ppt.slides[2].shapes if s.has_chart)
        states = [0, 1, 4, 0, 2]
        scores = [2, 3, 0, 4, 1]
        self.assertEqual(list(chart.series[0].values), [v*s/sum(scores) for v, s in zip(states, scores)])
        self.assertAlmostEqual(sum(chart.series[0].values), 0.5)
        self.assertEqual(first_change(self.page['steps']), 1)

    def test_missing_notes_create_no_new_notes_slide(self):
        del self.page['speaker_notes']
        self.assertFalse(self.render().slides[1].has_notes_slide)

    def test_missing_contrast_and_incomplete_steps_stop_export(self):
        for key, bad in [('steps', self.page['steps'][:1]), ('left_label', self.page['right_label']),
                         ('given', ' '), ('speaker_notes', ['hidden']), ('steps', [self.page['steps'][0]] * 2)]:
            old = self.page[key]
            with self.subTest(key=key, value=bad):
                self.page[key] = bad
                self.assertTrue(audit(self.spec))
                with self.assertRaises(ValueError):
                    self.render()
                self.page[key] = old
        del self.page['steps'][1]['why']
        self.assertTrue(audit(self.spec))

    def test_format_changes_do_not_supply_a_scientific_contrast(self):
        self.assertIsNone(first_change([dict(left='**12**  min', right='12 min')]))
        self.page['steps'][0]['right'] = '4 ' * 600
        with self.assertRaisesRegex(ValueError, 'example cell'):
            self.render()
