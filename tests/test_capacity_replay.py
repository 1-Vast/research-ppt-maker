"""Check staged explanations and signed per-group changes in the actual PPTX."""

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


def texts(slide):
    return [s.text for s in slide.shapes if s.has_text_frame and s.text]


class CapacityReplayTests(unittest.TestCase):
    def setUp(self):
        self.example = ROOT / 'examples/capacity-replay/spec.json'
        self.spec = json.loads(self.example.read_text(encoding='utf-8'))
        self.question, self.answer, _, self.results, _ = self.spec['slides']
        self.experiment = self.spec['research']['experiments'][0]
        self.panel = self.results['panels'][0]

    def render(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / 'slides.pptx'
            Deck(self.spec, self.example.parent).build(path, strict_layout=True)
            return Presentation(path)

    def test_hidden_cells_absent_and_shared_cells_stay_put(self):
        self.assertEqual(audit(self.spec), [])
        deck = self.render()
        self.assertEqual(len(deck.slides), 5)
        preview, answer = deck.slides[0], deck.slides[1]
        for key in ('left', 'right', 'why', 'name'):
            cell = self.answer['steps'][-1][key]
            self.assertNotIn(cell, texts(preview))
            self.assertIn(cell, texts(answer))
        self.assertNotIn('1 + 4 = 5', ' '.join(texts(preview)))
        self.assertEqual(preview.notes_slide.notes_text_frame.text, self.question['speaker_notes'])
        def boxes(slide):
            return [(s.text, s.left, s.top, s.width, s.height) for s in slide.shapes
                    if s.has_text_frame and s.text in ('预留', '4 点', '1 点', '8 点')]
        self.assertTrue(boxes(preview))
        self.assertEqual(boxes(preview), boxes(answer))

    def test_both_directions_and_zero_derive_from_source_values(self):
        for direction, expected in [('minimize', ['+10', '-2', '+6']), ('maximize', ['-10', '+2', '-6'])]:
            self.experiment['metric']['direction'] = direction
            text = texts(self.render().slides[3])
            for label in expected:
                self.assertIn(label, text)
        for row in self.experiment['results']:
            row['values'] = {k: -1 for k in row['values']}
        self.assertEqual(texts(self.render().slides[3]).count('0'), 6)

    def test_signed_changes_keep_small_differences_and_respect_nonfirst_baseline(self):
        self.spec['lang'] = 'en'
        self.panel['baseline'] = 'tier'
        self.experiment['comparisons'].pop()
        for row in self.experiment['results']:
            row['values'] = {'mean': -1.024, 'tier': -1.023}
        text = texts(self.render().slides[3])
        for value in ['-1.024', '-1.023', '+0.001']:
            self.assertIn(value, text)

    def test_prediction_requires_a_partial_prefix_and_its_matching_answer(self):
        for key, bad in [('show_steps', 0), ('show_steps', True), ('show_steps', 4),
                         ('title', 'stale'), ('given', 'private copy'), ('steps', [])]:
            with self.subTest(key=key):
                before = self.question.copy()
                self.question[key] = bad
                self.assertTrue(audit(self.spec))
                self.question.clear()
                self.question.update(before)
        self.question['science']['next_slide'] = 'reference'
        self.assertTrue(audit(self.spec))

    def test_invalid_comparison_and_ambiguous_target_fail(self):
        self.panel['baseline'] = 'unknown'
        self.assertTrue(audit(self.spec))
        self.panel['baseline'] = 'mean'
        self.results['panels'].append(dict(self.panel))
        self.assertTrue(audit(self.spec))
        self.results['panels'].pop()
        self.experiment['metric']['direction'] = 'target_match'
        for row in self.experiment['results']:
            row['target'] = 17
        self.assertTrue(audit(self.spec))
