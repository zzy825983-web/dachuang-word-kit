import copy
from contextlib import redirect_stdout,redirect_stderr
import io
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch
from zipfile import ZipFile

ROOT=Path(__file__).resolve().parents[1]
SKILL=ROOT/'skills/dachuang-word'
sys.path.insert(0,str(SKILL/'scripts'))
import project
from wordml import read_docx,signature_hash,children,first,text,paragraph,normalize


def fixture(target):
    with redirect_stdout(io.StringIO()):project.init(target)
    demo=ROOT/'examples/demo'
    for name in ('project.json','writing-rules.json','references.json'):
        shutil.copy2(demo/name,target/name)
    for name in ('sections','figures'):
        shutil.copytree(demo/name,target/name,dirs_exist_ok=True)
    return target


def checked(root,final=False):
    with redirect_stdout(io.StringIO()):return project.check_project(root,final)


class DataAndTemplateTests(unittest.TestCase):
    def setUp(self):
        self.temp=tempfile.TemporaryDirectory(prefix='dachuang-word-test-')
        self.root=fixture(Path(self.temp.name)/'project')

    def tearDown(self):self.temp.cleanup()

    def test_master_geometry_signature(self):
        _,doc=read_docx(self.root/'template/master.docx')
        manifest=project.load_json(self.root/'template/manifest.json')
        self.assertEqual(signature_hash(doc),manifest['layout_signature'])
        self.assertEqual(len(children(first(doc.documentElement,'w:body'),'w:tbl')),8)

    def test_all_original_research_support_fields_present(self):
        _,doc=read_docx(self.root/'template/master.docx')
        for phrase in ('负责人曾经参与科研的情况','指导教师承担科研课题情况','指导教师对本项目的支持情况'):
            self.assertIn(phrase,text(doc))

    def test_master_has_no_original_media_or_personal_metadata(self):
        with ZipFile(self.root/'template/master.docx') as z:
            self.assertFalse(any(n.startswith(('word/media/','customXml/','docProps/')) for n in z.namelist()))
            _,doc=read_docx(self.root/'template/master.docx')
            self.assertIsNone(re.search(r'(?<!\d)(?:1[3-9]\d{9}|20\d{10})(?!\d)',text(doc)))

    def test_fill_keeps_all_original_geometry(self):
        data,sections,refs,errors,_,_=checked(self.root,True)
        self.assertFalse(errors)
        job=project.prepare(self.root,data,sections,refs)
        _,doc=read_docx(Path(job['input_docx']))
        self.assertEqual(signature_hash(doc),project.load_json(self.root/'template/manifest.json')['layout_signature'])
        self.assertNotIn('{{',text(doc))
        self.assertEqual(len(job['images']),1)
        self.assertEqual(len(job['equations']),1)

    def test_paragraph_ppr_and_run_format_retained(self):
        _,doc=read_docx(self.root/'template/master.docx')
        p=next(p for p in doc.getElementsByTagName('w:p') if text(p)=='{{section.purpose}}')
        before=normalize(first(p,'w:pPr'))
        oldrun=normalize(first(p.getElementsByTagName('w:r')[0],'w:rPr'))
        new=paragraph(p,'新的正文')
        self.assertEqual(before,normalize(first(new,'w:pPr')))
        self.assertEqual(oldrun,normalize(first(new.getElementsByTagName('w:r')[0],'w:rPr')))

    def test_tampered_master_refused(self):
        data,sections,refs,*_=checked(self.root)
        master=self.root/'template/master.docx'
        master.write_bytes(master.read_bytes()+b'changed')
        with self.assertRaisesRegex(ValueError,'母版已发生改动'):project.prepare(self.root,data,sections,refs)

    def test_budget_mismatch_fails(self):
        d=project.load_json(self.root/'project.json');d['budget']['total']+=1
        (self.root/'project.json').write_text(json.dumps(d),encoding='utf-8')
        self.assertTrue(checked(self.root)[3])

    def test_duplicate_budget_subject_fails(self):
        d=project.load_json(self.root/'project.json');d['budget']['items'].append(copy.deepcopy(d['budget']['items'][1]))
        (self.root/'project.json').write_text(json.dumps(d),encoding='utf-8')
        self.assertTrue(any('科目重复' in e for e in checked(self.root)[3]))

    def test_background_required(self):
        d=project.load_json(self.root/'project.json');del d['background']
        (self.root/'project.json').write_text(json.dumps(d),encoding='utf-8')
        self.assertTrue(any('background' in e for e in checked(self.root)[3]))

    def test_missing_image_fails_before_word(self):
        (self.root/'figures/route.png').unlink()
        self.assertTrue(any('图片不存在' in e for e in checked(self.root)[3]))

    def test_image_path_must_stay_inside_project(self):
        errors,_=project.validate_blocks([dict(type='image',path='../outside.png',caption='图',width_cm=14)],self.root,'test')
        self.assertTrue(any('项目目录内' in e for e in errors))

    def test_invalid_table_diagnostic(self):
        errors,_=project.validate_blocks([dict(type='table',caption='表',headers=['甲','乙'],rows=[['甲']])],self.root,'test')
        self.assertTrue(errors)

    def test_standard_length_rejects_short_actual_application(self):
        d=project.load_json(self.root/'writing-rules.json');d['profile']='lab-standard'
        (self.root/'writing-rules.json').write_text(json.dumps(d),encoding='utf-8')
        self.assertFalse(checked(self.root)[3])
        self.assertTrue(any('篇幅' in e for e in checked(self.root,True)[3]))

    def test_example_not_allowed_for_unmarked_project(self):
        d=project.load_json(self.root/'project.json');d['project']['title']='实际项目'
        (self.root/'project.json').write_text(json.dumps(d),encoding='utf-8')
        self.assertTrue(any('示例模式' in e for e in checked(self.root)[3]))

    def test_more_than_six_members_reuse_original_row(self):
        data,sections,refs,*_=checked(self.root)
        data['members']=[dict(data['members'][i%5],student_id=f'DEMO{i+1:04d}') for i in range(9)]
        job=project.prepare(self.root,data,sections,refs)
        _,doc=read_docx(Path(job['input_docx']))
        rows=children(children(first(doc.documentElement,'w:body'),'w:tbl')[1],'w:tr')
        self.assertEqual(len(rows),22)
        self.assertNotIn('{{',text(doc))
        self.assertEqual(normalize(first(children(rows[18],'w:tc')[1],'w:tcPr')),normalize(first(children(rows[21],'w:tc')[1],'w:tcPr')))

    def test_nonempty_init_refused(self):
        with self.assertRaises(ValueError):project.init(self.root)

    def test_no_renderer_fallback(self):
        with patch.object(project.os,'name','posix'):
            with self.assertRaisesRegex(ValueError,'Microsoft Word'):project.export(self.root,{})


@unittest.skipUnless(os.environ.get('DAC_TEST_WORD')=='1','Set DAC_TEST_WORD=1 for native Word export')
class NativeWordTests(unittest.TestCase):
    def test_relocated_package_native_word_pdf_and_exact_frames(self):
        try:import pdfplumber
        except ImportError:self.skipTest('Geometry regression requires optional pdfplumber')
        with tempfile.TemporaryDirectory(prefix='dachuang-word-native-') as temp:
            base=Path(temp);installed=base/'已安装副本'/'dachuang-word'
            shutil.copytree(SKILL,installed,ignore=shutil.ignore_patterns('__pycache__'))
            target=base/'中文项目 有空格'
            r=subprocess.run([sys.executable,str(installed/'scripts/project.py'),'init',str(target)],cwd=base,capture_output=True,encoding='utf-8')
            self.assertEqual(r.returncode,0,r.stderr)
            for name in ('project.json','writing-rules.json','references.json'):shutil.copy2(ROOT/'examples/demo'/name,target/name)
            for name in ('sections','figures'):shutil.copytree(ROOT/'examples/demo'/name,target/name,dirs_exist_ok=True)
            r=subprocess.run([sys.executable,str(target/'project.py'),'check',str(target),'--final'],cwd=base,capture_output=True,encoding='utf-8',timeout=180)
            self.assertEqual(r.returncode,0,r.stdout+r.stderr)
            _,doc=read_docx(target/'build/申报书.docx')
            self.assertNotIn('[[IMAGE:',text(doc));self.assertNotIn('[[MATH:',text(doc))
            self.assertTrue(doc.getElementsByTagName('w:drawing'))
            self.assertTrue(doc.getElementsByTagName('m:oMath'))
            geometry=project.load_json(target/'template/reference-geometry.json')
            def frames(page):return [[round(x[k],3) for k in ('x0','top','x1','bottom')] for x in page.rects if (x['width']>20 and x['height']<2) or (x['width']<2 and x['height']>20)]
            with pdfplumber.open(target/'build/申报书.pdf') as pdf:
                self.assertEqual([pdf.pages[0].width,pdf.pages[0].height],geometry['paper_points'])
                self.assertEqual(frames(pdf.pages[0]),geometry['cover_rectangles'])
                self.assertEqual(frames(pdf.pages[-1]),geometry['opinion_rectangles'])
                for i,page in enumerate(pdf.pages,1):
                    foot=page.crop((0,page.height-60,page.width,page.height)).extract_text() or ''
                    self.assertEqual(''.join(foot.split()),f'{i}/{len(pdf.pages)}')


if __name__=='__main__':unittest.main()
