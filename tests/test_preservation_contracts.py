"""Protected slides must include shared settings and verifiable render evidence."""
import contextlib
import hashlib
import io
import json
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import Mock, patch
from zipfile import ZipFile

from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_CONNECTOR
from pptx.util import Inches

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'scripts'))
from review_deck import main as review_main
from slide_preservation import check_preservation
import render_slides


class PreservationContracts(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.folder = Path(temp.name)
        self.old, self.new = self.folder / 'old.pptx', self.folder / 'new.pptx'
        prs = Presentation()
        for i in range(2):
            slide = prs.slides.add_slide(prs.slide_layouts[6])
            slide.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1)).text = f'Page {i + 1}'
        prs.save(self.old)
        self.new.write_bytes(self.old.read_bytes())

    def rewrite(self, transforms, extras=None):
        with ZipFile(self.old) as source, ZipFile(self.new, 'w') as target:
            for name in source.namelist():
                data = source.read(name)
                target.writestr(name, transforms[name](data) if name in transforms else data)
            for name, data in (extras or {}).items():
                target.writestr(name, data)

    @staticmethod
    def xml_change(change):
        def transform(data):
            root = etree.fromstring(data)
            change(root)
            return etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
        return transform

    def test_shared_presentation_attributes_are_protected(self):
        self.rewrite({'ppt/presentation.xml': self.xml_change(lambda root: root.set('firstSlideNum', '10'))})
        result = check_preservation(self.old, self.new, {2})
        self.assertFalse(result['passed'])
        self.assertIn('presentation settings', result['issues'][0]['changed_parts'])

    def test_shared_view_properties_are_protected(self):
        self.rewrite({'ppt/viewProps.xml': self.xml_change(lambda root: root.set('lastView', 'notesView'))})
        result = check_preservation(self.old, self.new, {2})
        self.assertFalse(result['passed'])
        self.assertIn('ppt/viewProps.xml', result['issues'][0]['changed_parts'])

    def test_new_external_presentation_relationship_is_not_ignored(self):
        def append_relationship(root):
            etree.SubElement(root, '{http://schemas.openxmlformats.org/package/2006/relationships}Relationship',
                             Id='rId900', Type='https://example.invalid/relationships/shared-data',
                             Target='https://example.invalid/data', TargetMode='External')
        self.rewrite({'ppt/_rels/presentation.xml.rels': self.xml_change(append_relationship)})
        result = check_preservation(self.old, self.new, {2})
        self.assertFalse(result['passed'])
        self.assertIn('presentation relationships', result['issues'][0]['changed_parts'])

    def test_package_custom_properties_are_protected(self):
        def append_relationship(root):
            etree.SubElement(root, '{http://schemas.openxmlformats.org/package/2006/relationships}Relationship',
                             Id='rId900', Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties',
                             Target='docProps/custom.xml')
        def append_type(root):
            etree.SubElement(root, '{http://schemas.openxmlformats.org/package/2006/content-types}Override',
                             PartName='/docProps/custom.xml',
                             ContentType='application/vnd.openxmlformats-officedocument.custom-properties+xml')
        self.rewrite({'_rels/.rels': self.xml_change(append_relationship),
                      '[Content_Types].xml': self.xml_change(append_type)},
                     {'docProps/custom.xml': b'<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"/>'})
        result = check_preservation(self.old, self.new, {2})
        self.assertFalse(result['passed'])
        self.assertIn('docProps/custom.xml', result['issues'][0]['changed_parts'])

    def test_new_media_on_authorized_page_does_not_invalidate_protected_page(self):
        prs = Presentation(self.old)
        data = io.BytesIO()
        Image.new('RGB', (40, 20), 'red').save(data, 'PNG')
        data.seek(0)
        prs.slides[1].shapes.add_picture(data, Inches(1), Inches(3))
        prs.save(self.new)
        self.assertTrue(check_preservation(self.old, self.new, {2})['passed'])

    def test_unreferenced_new_part_is_outside_protected_dependency_closure(self):
        self.rewrite({}, {'unreferenced.txt': b'an unused output, not a slide dependency'})
        self.assertTrue(check_preservation(self.old, self.new, {2})['passed'])

    def test_api_rejects_malformed_or_boolean_page_mappings(self):
        for kwargs in ({'allowed': {True}}, {'allowed': {2}, 'added': {False}},
                       {'allowed': {2}, 'mapping': {1: True}}, {'allowed': {2}, 'mapping': []},
                       {'allowed': {2}, 'mapping': {1: 0}}):
            with self.subTest(kwargs=kwargs), self.assertRaises(ValueError):
                check_preservation(self.old, self.new, **kwargs)

    def render_dirs(self):
        folders = (self.folder / 'before-render', self.folder / 'after-render')
        for folder, deck in zip(folders, (self.old, self.new)):
            folder.mkdir()
            names = ['slide-001.png', 'slide-002.png']
            for name in names:
                Image.new('RGBA', (40, 20), (255, 255, 255, 255)).save(folder / name)
            manifest = dict(sha256=hashlib.sha256(deck.read_bytes()).hexdigest(), renderer='test',
                            expected_slides=2, rendered_slides=2, images=names)
            (folder / 'render_manifest.json').write_text(json.dumps(manifest), encoding='utf-8')
        return folders

    def test_renderer_only_closes_the_presentation_it_opened(self):
        application = Mock()
        presentation = application.Presentations.Open.return_value
        presentation.Slides.Count = 1
        presentation.PageSetup.SlideWidth = 800
        presentation.PageSetup.SlideHeight = 600
        client = Mock()
        client.DispatchEx.return_value = application
        with patch.dict(sys.modules, {'win32com': Mock(client=client), 'win32com.client': client}):
            render_slides.powerpoint(self.old, self.folder, 800, 1)
        presentation.Close.assert_called_once()
        application.Quit.assert_not_called()

    def test_shared_media_hashed_once_per_deck_and_changes_reach_every_consumer(self):
        prs = Presentation(self.old)
        data = io.BytesIO()
        Image.new('RGB', (40, 20), 'red').save(data, 'PNG')
        for slide in prs.slides:
            slide.shapes.add_picture(data, Inches(1), Inches(3))
        prs.save(self.old)
        media = 'ppt/media/image1.png'
        replacement = io.BytesIO()
        Image.new('RGB', (40, 20), 'blue').save(replacement, 'PNG')
        self.rewrite({media: lambda raw: replacement.getvalue()})
        reads = []
        original = ZipFile.read
        def traced(archive, name, *args, **kwargs):
            if name == media:
                reads.append(archive)
            return original(archive, name, *args, **kwargs)
        with patch.object(ZipFile, 'read', traced):
            report = check_preservation(self.old, self.new, set())
        self.assertEqual([i['baseline_page'] for i in report['issues'] if media in i['changed_parts']], [1, 2])
        self.assertEqual(len(reads), len(set(reads)))

    def test_new_manifests_bind_every_png_including_authorized_slides(self):
        folders = self.folder / 'first', self.folder / 'second'
        def draw(deck, dest, width, count):
            for n in range(1, count + 1):
                Image.new('RGB', (width, 240), 'white').save(dest / f'slide-{n:03d}.png')
        with patch.object(render_slides, 'libreoffice', draw), patch.object(render_slides, 'powerpoint', draw):
            for folder, deck in zip(folders, (self.old, self.new)):
                self.assertEqual(render_slides.main([str(deck), '--width', '320', '--output-dir', str(folder)]), 0)
        self.assertTrue(check_preservation(self.old, self.new, {2}, renders=folders)['render_hashes_verified'])
        Image.new('RGB', (320, 240), 'black').save(folders[1] / 'slide-002.png')
        with self.assertRaisesRegex(ValueError, 'slide-002.png'):
            check_preservation(self.old, self.new, {2}, renders=folders)

    def test_changed_source_during_render_never_publishes_a_fresh_manifest(self):
        out = self.folder / 'renders'
        def change(deck, dest, width, count):
            for n in range(1, count + 1):
                Image.new('RGB', (320, 240), 'white').save(dest / f'slide-{n:03d}.png')
            with deck.open('ab') as handle:
                handle.write(b'changed')
        with patch.object(render_slides, 'powerpoint', change), patch.object(render_slides, 'libreoffice', change):
            self.assertNotEqual(render_slides.main([str(self.old), '--output-dir', str(out)]), 0)
        self.assertFalse((out / 'render_manifest.json').exists())

    def test_manifest_cannot_claim_a_missing_authorized_page_render(self):
        folders = self.render_dirs()
        (folders[1] / 'slide-002.png').unlink()
        with self.assertRaisesRegex(ValueError, 'Missing or unreadable rendered page'):
            check_preservation(self.old, self.new, {2}, renders=folders)

    def test_non_object_manifest_reports_a_validation_error(self):
        folders = self.render_dirs()
        (folders[0] / 'render_manifest.json').write_text('[]', encoding='utf-8')
        with self.assertRaisesRegex(ValueError, 'Invalid render manifest'):
            check_preservation(self.old, self.new, {2}, renders=folders)

    def test_transparency_changes_are_pixel_changes(self):
        folders = self.render_dirs()
        Image.new('RGBA', (40, 20), (255, 255, 255, 128)).save(folders[1] / 'slide-001.png')
        result = check_preservation(self.old, self.new, {2}, renders=folders)
        self.assertFalse(result['passed'])
        self.assertEqual(result['issues'][0]['changed_parts'], ['rendered pixels'])

    def test_empty_page_map_still_requires_strict_mode(self):
        stderr = io.StringIO()
        with contextlib.redirect_stderr(stderr), self.assertRaises(SystemExit) as raised:
            review_main([str(self.new), '--page-map', ''])
        self.assertEqual(raised.exception.code, 2)
        self.assertIn('strict preservation requires', stderr.getvalue())

    def test_advisory_geometry_does_not_preempt_preservation_for_absent_transform(self):
        prs = Presentation(self.old)
        shape = prs.slides[0].shapes.add_connector(MSO_CONNECTOR.STRAIGHT, 0, 0, Inches(1), Inches(1))
        shape._element.spPr.remove(shape._element.spPr.xfrm)
        prs.save(self.old)
        self.new.write_bytes(self.old.read_bytes())
        report_path = self.folder / 'report.json'
        with contextlib.redirect_stdout(io.StringIO()):
            code = review_main([str(self.new), '--baseline', str(self.old), '--allowed-pages', '2',
                                '--strict-preservation', '--output', str(report_path)])
        self.assertEqual(code, 0)
        self.assertTrue(json.loads(report_path.read_text(encoding='utf-8'))['preservation']['passed'])


if __name__ == '__main__':
    unittest.main()
