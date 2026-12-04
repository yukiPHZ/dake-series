"""Quality rejection, original protection, candidate selection, CLI contracts."""
from pathlib import Path
import argparse
import ast
import hashlib
import json
import multiprocessing
import os
import subprocess
import sys
import tempfile
import time
import unittest
from unittest.mock import patch

APP=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(APP))
import main
import adaptive
import pikepdf as pdf
from benchmark import add_document_page, add_interactive, image_page, save_fixture, scanned_document, write_compact_pdf


class Regression(unittest.TestCase):
    def setUp(self):
        self.temp=tempfile.TemporaryDirectory()
        self.folder=Path(self.temp.name)
        self.source=self.folder/'テスト document.pdf'
        with pdf.Pdf.new() as d:
            for n in range(3): add_document_page(d,n+1)
            save_fixture(d, self.source)
        self.profile=adaptive.analyze(self.source)

    def tearDown(self):
        self.temp.cleanup()

    def test_structural_damage_rejected(self):
        for damage in ('missing','order','geometry','text'):
            path=self.folder/f'{damage}.pdf'
            with pdf.open(self.source) as d:
                if damage == 'missing':
                    del d.pages[1]
                elif damage == 'order':
                    d.pages.reverse()
                elif damage == 'geometry':
                    d.pages[1].Rotate = 90
                else:
                    d.pages[1].Contents = d.make_stream(b"")
                save_fixture(d, path)
            with self.assertRaises(ValueError, msg=damage):
                adaptive.verify_candidate(self.source, path, self.profile, 'B_balanced')

    def test_drawing_width_cases(self):
        fixture = self.folder / 'drawing-width-cases.pdf'
        with pdf.Pdf.new() as d:
            for content in (b'.8 g 50 50 200 200 re f', b'.3 w 50 100 m 300 100 l S',
                            b'1 w 50 100 m 300 100 l S'):
                page = d.add_blank_page()
                page.Contents = d.make_stream(content)
            save_fixture(d, fixture)
        profile = adaptive.analyze(fixture)
        self.assertEqual(profile['protected_pages'], [1])
        self.assertEqual(profile['kind'], 'drawing')

    def test_interactive_damage_rejected(self):
        source = self.folder / 'interactive.pdf'
        with pdf.Pdf.new() as doc:
            add_interactive(doc)
            save_fixture(doc, source)
        profile = adaptive.analyze(source)
        for kind in ('link', 'annotation', 'form', 'outline', 'attachment'):
            target = self.folder / f'no-{kind}.pdf'
            with pdf.open(source) as doc:
                if kind == 'link':
                    doc.pages[0].Annots[0].Dest = pdf.Array([doc.pages[0].obj, pdf.Name.Fit])
                elif kind == 'annotation':
                    del doc.pages[0].Annots[1]
                elif kind == 'form':
                    doc.Root.AcroForm.Fields[0].V = pdf.String('different')
                elif kind == 'outline':
                    del doc.Root.Outlines
                else:
                    del doc.attachments['sample.txt']
                save_fixture(doc, target)
            with self.subTest(kind=kind), self.assertRaises(ValueError):
                adaptive.verify_candidate(source, target, profile, 'A_lossless')

    def test_worker_preserves_internal_error_detail(self):
        source=self.source
        class Connection:
            def __init__(self): self.sent=[];self.read=False
            def recv(self):
                if self.read: raise EOFError
                self.read=True;return ('compress',7,source)
            def send(self,value): self.sent.append(value)
            def close(self): pass
        connection=Connection()
        context={'stage':'analysis.drawings','page_index':4,'candidate':None,
                 'exception_type':'TypeError','exception_message':'bad width'}
        with patch.object(main,'compress_pdf',side_effect=main.CompressError('error_unknown','bad width',context)), \
             patch.object(main,'write_app_debug_log') as log:
            main.pdf_worker(connection)
        event,payload=connection.sent[-1]
        self.assertEqual(event,'error')
        self.assertEqual(payload,(7,'error_unknown','bad width',context))
        self.assertEqual(log.call_args.kwargs['context'],context)

    def test_app_log_fallback_keeps_error_context(self):
        context={'stage':'analysis.drawings','page_index':4,'candidate':None,
                 'exception_type':'TypeError','exception_message':'bad width'}
        with patch.object(main,'write_debug_log',return_value=None), \
             patch.object(main,'app_log_dir',return_value=self.folder/'logs'):
            main.write_app_debug_log('PDF worker failed',exc=TypeError('bad width'),context=context)
        content=next((self.folder/'logs').glob('*.log')).read_text(encoding='utf-8')
        for expected in ('stage=analysis.drawings','page_index=4','candidate=None',
                         'exception_type=TypeError','exception_message=bad width','TypeError: bad width'):
            self.assertIn(expected,content)

    def test_raster_stamp_and_lines_rejected(self):
        # No native text: only the visual checker can catch this loss.
        raster=self.folder/'raster.pdf'
        with scanned_document() as image, pdf.Pdf.new() as doc:
            image_page(doc, image)
            save_fixture(doc, raster)
        profile = adaptive.analyze(raster)
        for name, rect in [('stamp', '450 64 100 55'), ('lines', '30 90 410 52')]:
            out = self.folder / f'{name}.pdf'
            with pdf.open(raster) as doc:
                prior = doc.pages[0].Contents.read_bytes()
                doc.pages[0].Contents = doc.make_stream(prior + f"\n1 g {rect} re f".encode())
                save_fixture(doc, out)
            with self.assertRaises(ValueError, msg=name):
                adaptive.verify_candidate(raster, out, profile, 'C_document')

    def test_original_and_numbering(self):
        digest=hashlib.sha256(self.source.read_bytes()).hexdigest()
        old=self.source.with_name(self.source.stem+'_compressed.pdf');old.write_bytes(b'do not overwrite')
        a=main.compress_pdf(self.source);b=main.compress_pdf(self.source)
        self.assertTrue(a.output_path.name.endswith('_compressed_2.pdf'))
        self.assertTrue(b.output_path.name.endswith('_compressed_3.pdf'))
        self.assertEqual(old.read_bytes(),b'do not overwrite')
        self.assertEqual(digest,hashlib.sha256(self.source.read_bytes()).hexdigest())
        self.assertFalse(list(self.folder.glob('.dake_pdf_compress_*')))

    def test_selection_is_not_minimum_size(self):
        good={'name':'A_lossless','size':500,'checks':'passed','seconds':1,'worst':{'mae':0,'ink_loss':0}}
        degraded={'name':'B_balanced','size':490,'checks':'passed','seconds':5,'worst':{'mae':0.02,'ink_loss':0.01}}
        self.assertEqual(adaptive.choose_candidate([good,degraded],1000)['name'],'A_lossless')
        self.assertIsNone(adaptive.choose_candidate([dict(good,size=1000)],1000))

    def test_missing_dependency_is_explicit_error(self):
        with patch.object(adaptive, 'library', side_effect=ImportError('missing')):
            with self.assertRaises(main.CompressError) as error:
                main.compress_pdf(self.source)
        self.assertEqual(error.exception.message_key, 'error_dependency_missing')

    def test_bitonal_group4_preserves_pixels(self):
        source = self.folder / 'fax.pdf'
        target = self.folder / 'group4.pdf'
        with scanned_document() as image, pdf.Pdf.new() as doc:
            with image.convert("L").point(lambda x: 255 if x > 170 else 0, mode="1") as bits:
                image_page(doc, bits)
            save_fixture(doc, source)
        adaptive.create_candidate(source, target, 'C_bitonal_fax')
        with pdf.open(target) as doc:
            self.assertEqual(doc.pages[0].get_images()['/Im'].Filter, pdf.Name.CCITTFaxDecode)
        profile = adaptive.analyze(source)
        result = adaptive.verify_candidate(source, target, profile, 'C_bitonal_fax')
        self.assertEqual(result['worst']['mae'], 0)

    def test_duplicate_images_are_reused(self):
        from PIL import Image

        source = self.folder / 'repeated.pdf'
        target = self.folder / 'deduplicated.pdf'
        with Image.new('RGB', (32, 32), 'red') as image, pdf.Pdf.new() as doc:
            image_page(doc, image)
            image_page(doc, image)
            save_fixture(doc, source)
        adaptive.create_candidate(source, target, 'A_lossless')
        with pdf.open(target) as doc:
            first, second = (page.get_images()['/Im'] for page in doc.pages)
            self.assertEqual(first.objgen, second.objgen)

    def test_timeout(self):
        with self.assertRaises(TimeoutError):
            adaptive.run_candidate(self.source, self.folder/'out.pdf', self.profile, 'A_lossless',
                                   lambda key: None, 0.001)

    def test_ui_text(self):
        tree=ast.parse((APP/'main.py').read_text(encoding='utf-8'))
        missing=set()
        for node in ast.walk(tree):
            if isinstance(node,ast.Subscript) and isinstance(node.value,ast.Name) and node.value.id=='UI_TEXT' and isinstance(node.slice,ast.Constant):
                if node.slice.value not in main.UI_TEXT: missing.add(node.slice.value)
            if isinstance(node,ast.keyword) and node.arg=='text' and isinstance(node.value,ast.Constant) and isinstance(node.value.value,str):
                self.assertFalse(any(ord(c)>127 for c in node.value.value))
        self.assertFalse(missing)
        self.assertEqual(main.WINDOW_SIZE,'860x740');self.assertEqual(main.WINDOW_MIN_SIZE,(760,720))
        self.assertEqual(main.UI_TEXT['footer_kaitori'], '戸建買取査定')
        self.assertEqual(main.UI_TEXT['footer_author'], 'by Yukihiko Kikuta')


def cli_suite(command, folder):
    folder.mkdir(parents=True,exist_ok=True)
    one=folder/'正常 one.pdf';two=folder/'正常 two.pdf'
    for target in (one,two):
        with pdf.Pdf.new() as d:
            add_document_page(d)
            save_fixture(d, target)
    invalid=folder/'broken.pdf';invalid.write_bytes(b'%PDF-1.7 broken')
    other=folder/'file.txt';other.write_text('not a pdf')
    empty=folder/'compact.pdf'
    write_compact_pdf(empty)
    cases=[('help',['--help-cli'],0),('one',['--from-shimarisu','--inputs',str(one)],0),
           ('many',['--from-shimarisu','--inputs',str(one),str(two)],0),
           ('missing',['--from-shimarisu','--inputs',str(folder/'missing.pdf')],1),
           ('not_pdf',['--from-shimarisu','--inputs',str(other)],1),
           ('broken',['--from-shimarisu','--inputs',str(invalid)],1),
           ('no_inputs',['--from-shimarisu'],1),
           ('no_reduction',['--from-shimarisu','--inputs',str(empty)],1)]
    results=[]
    for name,args,code in cases:
        start=time.monotonic()
        env=dict(os.environ,DAKE_PDF_COMPRESS_DEBUG='1',PYTHONIOENCODING='utf-8')
        p=subprocess.run(command+args,capture_output=True,timeout=180,env=env)
        out=p.stdout.decode('utf-8');err=p.stderr.decode('utf-8')
        assert p.returncode==code,(name,p.returncode,out,err)
        assert 'Traceback' not in out+err,(name,out,err)
        if code==0:
            assert not err,(name,err)
            if name!='help':
                paths=out.strip().splitlines()
                assert len(paths)==(2 if name=='many' else 1)
                assert all(Path(x).is_file() for x in paths),(name,paths)
        else:
            assert not out and err.strip() and len(err.strip().splitlines())==1,(name,out,err)
        results.append({'case':name,'exit':p.returncode,'stdout':out,'stderr':err,'seconds':time.monotonic()-start})
    return results


if __name__=='__main__':
    multiprocessing.freeze_support()
    if '--cli' in sys.argv:
        parser = argparse.ArgumentParser()
        parser.add_argument('--cli', choices=('source', 'exe'), required=True)
        parser.add_argument('--exe', type=Path)
        parser.add_argument('--out', type=Path, required=True)
        args = parser.parse_args()
        if args.cli == 'exe' and args.exe is None:
            parser.error('--cli exe requires --exe')
        command = [sys.executable, str(APP / 'main.py')] if args.cli == 'source' else [str(args.exe.resolve())]
        result = cli_suite(command, args.out.resolve())
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        unittest.main()
