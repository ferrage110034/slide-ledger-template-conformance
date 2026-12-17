"""Regression tests for strict evidence, contracts, publishing and edit selection."""
import json
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from pptx import Presentation
from pptx.util import Inches
from pptlib.audit import audit_deck, contract_report, _numbers
from pptlib.build import _find_body_shape, _apply_edit
from pptlib.evidence import build_evidence_entry
from pptlib.publish import publish_deck

class StrictTests(unittest.TestCase):
    def make_deck(self, root, quote='Value 12', page=1, paper=True):
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        slide.shapes.title.text = 'Value 12'
        slide.placeholders[1].text = 'Value 12'
        slide.notes_slide.notes_text_frame.text = 'Explain the measured result and the limitations of the study.'
        prs.save(root/'deck.pptx')
        entry = {'slide_number':1, 'slide_id':'S1','role':'results','status':'mapped',
                 'claims':[{'claim':'Value 12','source':[{'page':page,'quote':quote}]}]}
        (root/'evidence_map.json').write_text(json.dumps({'slides':[entry]}))
        (root/'result.json').write_text(json.dumps({'status':'success','case_id':'x'}))
        (root/'plan.json').write_text('{}')
        if paper:
            (root/'paper.json').write_text(json.dumps({'pages':[{'page':1,'text':'Value 312'}, {'page':2,'text':'Value 12'}]}))
    def checks(self, root):
        return {c['id']:c for c in audit_deck(root)['checks']}
    def test_wrong_page_rejected_even_when_quote_exists_elsewhere(self):
        with tempfile.TemporaryDirectory() as td:
            p=Path(td); self.make_deck(p)
            self.assertFalse(self.checks(p)['quote_verification']['passed'])
    def test_unverified_quote_cannot_supply_number(self):
        with tempfile.TemporaryDirectory() as td:
            p=Path(td); self.make_deck(p, quote='Invented value 12')
            c=self.checks(p)
            self.assertFalse(c['quote_verification']['passed'])
            self.assertFalse(c['numeric_source_presence']['passed'])
    def test_numeric_tokens_not_substrings(self):
        with tempfile.TemporaryDirectory() as td:
            p=Path(td); self.make_deck(p, quote='Value 312')
            self.assertFalse(self.checks(p)['numeric_trace']['passed'])
    def test_valid_page_quote_numeric_pass(self):
        with tempfile.TemporaryDirectory() as td:
            p=Path(td); self.make_deck(p, page=2)
            c=self.checks(p)
            self.assertTrue(c['quote_verification']['passed'])
            self.assertTrue(c['numeric_trace']['passed'])
    def test_missing_extract_is_skipped(self):
        with tempfile.TemporaryDirectory() as td:
            p=Path(td); self.make_deck(p, paper=False)
            report=audit_deck(p)
            c={x['id']:x for x in report['checks']}
            self.assertIsNone(c['numeric_trace']['passed'])
            self.assertEqual(report['summary']['skipped'],2)
            self.assertNotEqual(report['status'],'success')
    def test_unstructured_source_cannot_supply_number(self):
        with tempfile.TemporaryDirectory() as td:
            p=Path(td); self.make_deck(p)
            evidence=json.loads((p/'evidence_map.json').read_text())
            evidence['slides'][0]['claims'][0]['source']=['Value 12']
            (p/'evidence_map.json').write_text(json.dumps(evidence))
            checks=self.checks(p)
            self.assertFalse(checks['quote_verification']['passed'])
            self.assertFalse(checks['numeric_source_presence']['passed'])
    def test_font_exception_is_skipped(self):
        with tempfile.TemporaryDirectory() as td:
            p=Path(td); self.make_deck(p, page=2)
            with patch('pptlib.audit.font_report',side_effect=RuntimeError('font backend unavailable')):
                self.assertIsNone(self.checks(p)['fonts_available']['passed'])
    def test_percent_is_distinct(self):
        self.assertNotEqual(_numbers('12%')[0]['norm'],_numbers('12')[0]['norm'])
    def test_contract_recursive_types_enum_bool(self):
        case={'output_contract':{'type':'object','required':['count','obj','status'], 'properties':{
            'count':{'type':'integer'}, 'status':{'type':'string','enum':['success']},
            'obj':{'type':'object','required':['items'],'properties':{'items':{'type':'array','items':{'type':'number'}}}}}}}
        r=contract_report({'count':True,'status':'bad','obj':{'items':[False]}},case)
        self.assertEqual(len(r['type_warnings']),3)
    def test_description_does_not_override_declared_type(self):
        r=contract_report({'x':{}},{'output_contract':{'x':{'type':'object','description':'array of string explanations'}}})
        self.assertEqual(r['type_warnings'],[])
    def test_right_column_coverage(self):
        p={'title':'A','left':{'bullets':['left']},'right':{'bullets':['right']},
           'claims':[{'claim':'left','source':{'page':1}}]}
        e=build_evidence_entry(p,1,'S1','results','A','x')
        self.assertEqual(e['status'],'partial')
        self.assertIn('right',e['unmapped_text'])
        self.assertEqual(e['verification_status'],'unverified')
    def test_page_source_maps_both_columns_and_caption(self):
        p={'title':'A','source':{'page':1},'left':{'bullets':['left']},
           'right':{'bullets':['right'],'visual':{'caption':'caption','source':{'page':1}}}}
        e=build_evidence_entry(p,1,'S1','results','A','x')
        self.assertEqual(e['status'],'mapped')
        self.assertEqual({c['claim'] for c in e['claims']},{'A','left','right','caption'})
        self.assertEqual(e['verification_status'],'unverified')
    def test_nullable_contract(self):
        self.assertEqual(contract_report({'x':None},{'output_contract':{'x':{'type':['null','string']}}})['type_warnings'],[])
    def test_ambiguous_body_and_invalid_explicit_id_fail(self):
        prs=Presentation(); slide=prs.slides.add_slide(prs.slide_layouts[3])
        with self.assertRaises(ValueError): _find_body_shape(slide,{})
        with self.assertRaises(ValueError): _find_body_shape(slide,{'body_shape_id':999})
        target=slide.placeholders[1]
        self.assertEqual(_find_body_shape(slide,{'body_shape_id':target.shape_id}).shape_id,target.shape_id)
    def test_title_without_placeholder_refuses_duplicate(self):
        prs=Presentation();slide=prs.slides.add_slide(prs.slide_layouts[6])
        slide.shapes.add_textbox(Inches(1),Inches(1),Inches(3),Inches(1)).text='Old title'
        with self.assertRaises(ValueError): _apply_edit(slide,{'title':'New'},{'mode':'edit'})
        self.assertEqual(len(slide.shapes),1)
    def test_publish_audit_exception_cannot_reuse_success(self):
        with tempfile.TemporaryDirectory() as td:
            p=Path(td);src=p/'src';src.mkdir();self.make_deck(src)
            (src/'audit_report.json').write_text('{"status":"success"}')
            with patch('pptlib.publish.audit_deck',side_effect=RuntimeError('injected audit failure')):
                r=publish_deck(src,None,p/'out',auto_render=False)
            self.assertEqual(r['status'],'failed')
            final=json.loads((p/'out/result.json').read_text())
            self.assertTrue(any('injected audit failure' in x for x in final['errors']))
    def test_publish_type_error_forces_partial(self):
        with tempfile.TemporaryDirectory() as td:
            p=Path(td);src=p/'src';src.mkdir();self.make_deck(src)
            (src/'audit_report.json').write_text('{"status":"success"}')
            case=p/'case.json';case.write_text(json.dumps({'output_contract':{'slide_count':{'type':'boolean'}}}))
            values=p/'values.json';values.write_text('{"slide_count":3}')
            r=publish_deck(src,case,p/'out',contract_values_path=values,auto_render=False,run_audit=False)
            self.assertEqual(r['status'],'partial')
            self.assertTrue(json.loads((p/'out/contract_check.json').read_text())['type_warnings'])

if __name__=='__main__': unittest.main()
