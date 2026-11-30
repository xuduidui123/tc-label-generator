import io
import os
import tempfile
import sys
from types import SimpleNamespace
from unittest.mock import MagicMock
import json
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

import fitz
import pandas as pd
from openpyxl import load_workbook
import rules
import engine


def sample(**updates):
    row = {'产品品名':'收纳盒', '产品英文名':'Go Cook Storage Box', 'PO号':'380123',
           'TPNB':'123456789', 'TPND':'012345678', 'ITF':'05063638227053',
           'EAN':'5063638226940', 'category':'Cook & Dining', '总外箱数':'10',
           '外箱装量':'12', '内盒装量':'4', '毛重':'2', '净重':'1',
           '外箱长':'10', '外箱宽':'10', '外箱高':'10', '内盒是否直接接触CDU':'N'}
    row.update(updates)
    return row


class RuleTests(unittest.TestCase):
    def issues(self, row, selected=None):
        return rules.preflight(pd.DataFrame([row]), selected or rules.ALL_TYPES)

    def test_valid_uk_and_ce(self):
        self.assertEqual(self.issues(sample()), [])
        self.assertEqual(self.issues(sample(PO号='999123', CEORMSNO='2005101001984', SKU='123456789')), [])

    def test_fractional_ratio_is_rejected(self):
        self.assertTrue(self.issues(sample(外箱装量='10'), ['BD']))
        with self.assertRaises(ValueError): rules.derive_bd_barcode('05063638227053', '10', '4')

    def test_itf_quantities(self):
        for qty in ['0', '-1', 'abc1', '1.2', 'NaN', 'Infinity']:
            with self.subTest(qty=qty): self.assertTrue(self.issues(sample(内盒装量=qty), ['ITF']))

    def test_equal_invalid_quantities_do_not_bypass_validation(self):
        for qty in ['0','NaN','abc1','-2']:
            with self.subTest(qty=qty):
                self.assertTrue(self.issues(sample(外箱装量=qty,内盒装量=qty), ['BD']))

    def test_optional_inner_and_equal_quantity(self):
        for qty in ['', '12']:
            row = sample(内盒装量=qty, 是否要做BD='N' if qty == '' else '')
            self.assertEqual(self.issues(row), [])
            self.assertEqual(rules.requested_kinds(row, rules.ALL_TYPES), ['outer','itf_uk'])

    def test_bd_missing_inputs_cannot_pass_preflight(self):
        minimal = {'产品品名': '收纳盒', 'PO号': '380123'}
        self.assertEqual({i['列'] for i in self.issues(minimal, ['BD'])},
                         {'ITF', '外箱装量', '内盒装量'})
        for field in ['ITF', '外箱装量', '内盒装量']:
            for value in ['', None, '   ']:
                with self.subTest(field=field, value=value):
                    self.assertIn(field, {i['列'] for i in self.issues(sample(**{field: value}), ['BD'])})
        self.assertEqual(self.issues({**minimal, '是否要做BD': 'N'}, ['BD']), [])
        self.assertTrue(self.issues({**minimal, '是否要做BD': 'Y'}, ['BD']))

    def test_bd_valid_inputs_and_bad_itf(self):
        self.assertEqual(self.issues(sample(), ['BD']), [])
        for itf in ['123', 'abcdefghijklmno']:
            self.assertTrue(self.issues(sample(ITF=itf), ['BD']))
        self.assertTrue(self.issues(sample(外箱装量='2'), ['BD']))

    def test_inner_cdu_confirmation_and_printed_text(self):
        row = sample(内盒是否直接接触CDU='')
        self.assertIn('内盒是否直接接触CDU', {i['列'] for i in self.issues(row, ['内盒'])})
        self.assertEqual(self.issues(row, ['ITF', 'BD']), [])
        remembered = {row['ITF']: ('', 'Y')}
        self.assertEqual(rules.preflight(pd.DataFrame([row]), ['内盒'], remembered), [])
        self.assertEqual(rules.enrich_row(row, remembered)['有CDU加印文字内盒版'], rules._CDU)
        row['内盒是否直接接触CDU'] = 'N'
        self.assertNotIn('有CDU加印文字内盒版', rules.enrich_row(row, remembered))
        row['内盒是否直接接触CDU'] = '待确认'
        self.assertTrue(rules.preflight(pd.DataFrame([row]), ['内盒'], remembered))
        self.assertEqual(self.issues(sample(内盒是否直接接触CDU='', 是否要做内盒='N'), ['内盒']), [])

    def test_same_itf_conflicting_inner_cdu_is_blocked(self):
        rows = [sample(内盒是否直接接触CDU='Y'), sample(内盒是否直接接触CDU='N')]
        self.assertTrue(any('冲突' in i['问题'] for i in rules.preflight(pd.DataFrame(rows), ['内盒'])))

    def test_required_fields_depend_on_label(self):
        row = {'产品品名':'收纳盒','产品英文名':'Box','PO号':'380','ITF':'05063638227053',
               'TPNB':'123456789','TPND':'012345678','外箱装量':'12'}
        self.assertEqual(self.issues(row, ['ITF']), [])
        self.assertTrue(self.issues(row, ['外箱']))
        self.assertTrue(self.issues({**row,'TPNB':'/'}, ['ITF']))

    def test_stale_formula_values_recomputed(self):
        row = rules.enrich_row(sample(订单国家='CE', 外箱尺寸='old', BD条码号='old',
                                     双人抬标识='双人抬', 外箱文件命名列='old', 有CDU加印文字='old'))
        self.assertEqual(row['订单国家'], 'UK')
        self.assertEqual(row['外箱尺寸'], '10*10*10cm')
        self.assertEqual(row['BD条码号'], '02050636382270533703')
        self.assertEqual(row['双人抬标识'], '')
        self.assertNotIn('外箱文件命名列', row)
        self.assertNotIn('有CDU加印文字', row)

    def test_same_name_different_codes_never_dedup(self):
        rows = pd.DataFrame([sample(),sample(ITF='05063446647500')])
        plan = rules.build_plan(rows, ['内盒','ITF','BD'])
        self.assertEqual(len(plan), 6)
        self.assertEqual(len({p['name'] for p in plan}),6)
        self.assertTrue(all(p['duplicate_of'] is None for p in plan))

    def test_content_changes_same_code_never_dedup(self):
        rows = pd.DataFrame([sample(),sample(内盒装量='6')])
        plan = rules.build_plan(rows, ['BD'])
        self.assertNotEqual(plan[0]['name'],plan[1]['name'])

    def test_identical_records_merge(self):
        plan = rules.build_plan(pd.DataFrame([sample(),sample()]),['BD'])
        self.assertEqual(plan[1]['duplicate_of'],2)
        self.assertEqual(plan[0]['name'],plan[1]['name'])

    def test_fingerprint_changes_for_all_inputs(self):
        df = pd.DataFrame([sample()])
        base = rules.input_fingerprint(df,['ITF'],{})
        self.assertNotEqual(base,rules.input_fingerprint(pd.DataFrame([sample(内盒装量='6')]),['ITF'],{}))
        self.assertNotEqual(base,rules.input_fingerprint(df,['BD'],{}))
        self.assertNotEqual(base,rules.input_fingerprint(df,['ITF'],{'05063638227053':('Y','')}))

    def test_explicit_exclusions(self):
        row = sample(PO号='', 是否需要ITF_UK='')
        row.update({'是否需要ITF-UK':'N','是否需要ITF-CE':'N'})
        self.assertEqual(self.issues(row,['ITF']),[])
        self.assertEqual(rules.build_plan(pd.DataFrame([row]),['ITF']),[])

    def test_cdu_conflicts(self):
        df = pd.DataFrame([['05063638227053','Y',''],['05063638227053','N','']],columns=rules.CDU_COLS)
        with self.assertRaises(ValueError): rules.cdu_df_to_map(df)

    def test_blank_template_has_no_formulas_or_sample_orders(self):
        wb = load_workbook(io.BytesIO(engine.build_blank_template()))
        ws = wb['数据源']
        self.assertTrue(all(c.data_type != 'f' for row in ws for c in row))
        self.assertTrue(all(c.value is None for c in ws[2]))
        self.assertNotIn('BD条码号',[c.value for c in ws[1]])
        self.assertEqual(ws['G501'].number_format,'@')

    def test_invalid_weight_and_switch(self):
        self.assertTrue(self.issues(sample(净重='3')))
        self.assertTrue(self.issues(sample(是否要做BD='maybe')))


class BatchTests(unittest.TestCase):
    @staticmethod
    def write_pdf(row, work, out, profile):
        doc=fitz.open(); page=doc.new_page(width=400,height=150)
        page.insert_text((20,40),'Test label')
        doc.save(Path(out, rules.resolved_name('bd',row)+'.pdf'))
        doc.close()

    def test_validation_runs_before_rendering(self):
        with patch.object(engine,'_install_fonts') as fonts:
            with self.assertRaises(ValueError): engine.run_all(pd.DataFrame([sample(内盒装量='0')]),['BD'])
            fonts.assert_not_called()

    def test_missing_bd_inputs_block_entire_batch_before_rendering(self):
        rows = [sample(), {'产品品名': '收纳盒', 'PO号': '380123'}]
        with patch.object(engine, '_install_fonts') as fonts, patch.object(engine, 'gen_bd') as render:
            with self.assertRaisesRegex(ValueError, '数据体检未通过'):
                engine.run_all(pd.DataFrame(rows), ['BD'])
            fonts.assert_not_called()
            render.assert_not_called()

    def test_unconfirmed_inner_cdu_blocks_backend(self):
        with patch.object(engine, '_install_fonts') as fonts:
            with self.assertRaisesRegex(ValueError, '数据体检未通过'):
                engine.run_all(pd.DataFrame([sample(内盒是否直接接触CDU='')]), ['内盒'])
            fonts.assert_not_called()

    def test_failed_first_duplicate_retries_and_packages_only_success(self):
        calls=[]
        def render(*args):
            calls.append(1)
            self.write_pdf(*args)
            if len(calls)==1: raise RuntimeError('conversion failed after writing')
        with patch.object(engine,'_install_fonts'), patch.object(engine,'gen_bd',side_effect=render):
            batch=engine.run_all(pd.DataFrame([sample(),sample(),sample()]),['BD'])
        self.assertEqual([x['状态'] for x in batch['results']],['失败','成功','跳过'])
        self.assertEqual(len(batch['pdfs']),1)
        with zipfile.ZipFile(io.BytesIO(batch['zip_data'])) as archive:
            self.assertEqual(sum(n.endswith('.pdf') for n in archive.namelist()),1)
            self.assertIn('生成明细.csv',archive.namelist())
            self.assertEqual(json.loads(archive.read('批次信息.json'))['failed'],1)

    def test_entirely_failed_job_excludes_partial_pdf(self):
        def fail(*args):
            self.write_pdf(*args)
            raise RuntimeError('failure')
        with patch.object(engine,'_install_fonts'),patch.object(engine,'gen_bd',side_effect=fail):
            batch=engine.run_all(pd.DataFrame([sample()]),['BD'])
        self.assertEqual(batch['pdfs'],{})


class PageTests(unittest.TestCase):
    def setUp(self):
        self.directory = tempfile.TemporaryDirectory()
        self.addCleanup(self.directory.cleanup)
        env = patch.dict(os.environ, {'CDU_DB_PATH': str(Path(self.directory.name) / 'cdu.sqlite3'), 'CDU_DATABASE_URL': ''})
        env.start()
        self.addCleanup(env.stop)

    def test_cdu_save_and_new_session_automatic_match(self):
        from streamlit.testing.v1 import AppTest
        import cdu_store
        app = str(Path(__file__).resolve().parents[1] / 'app.py')
        at = AppTest.from_file(app)
        at.session_state['input_df'] = pd.DataFrame([sample(内盒是否直接接触CDU='')])
        at.run()
        self.assertFalse(at.exception)
        self.assertTrue(any('未确认' in warning.value for warning in at.warning))
        self.assertTrue(next(b for b in at.button if b.label == '🚀 开始生成').disabled)
        key = next(k for k in at.session_state.filtered_state if k.startswith('confirm_cdu_'))
        at.session_state[key] = {'edited_rows': {0: {'内盒是否直接接触CDU': '是'}}, 'added_rows': [], 'deleted_rows': []}
        at.run()
        self.assertFalse(next(b for b in at.button if b.label == '🚀 开始生成').disabled)
        # AppTest has no data-editor interaction API; submit its edit state again with the button event.
        at.session_state[key] = {'edited_rows': {0: {'内盒是否直接接触CDU': '是'}}, 'added_rows': [], 'deleted_rows': []}
        next(b for b in at.button if b.label == '保存本批次 CDU 设置，下次自动匹配').click().run()
        self.assertFalse(at.exception)
        self.assertEqual(cdu_store.load_settings()[sample()['ITF']], ('', 'Y'))
        reopened = AppTest.from_file(app)
        reopened.session_state['input_df'] = pd.DataFrame([sample(内盒是否直接接触CDU='')])
        reopened.run()
        self.assertFalse(reopened.exception)
        self.assertFalse(reopened.error)
        self.assertFalse(next(b for b in reopened.button if b.label == '🚀 开始生成').disabled)
        self.assertIn('已记忆', str([table.value for table in reopened.dataframe]))

    def test_bd_only_missing_inputs_disable_generate(self):
        from streamlit.testing.v1 import AppTest
        at = AppTest.from_file(str(Path(__file__).resolve().parents[1] / 'app.py')).run()
        at.session_state['input_df'] = pd.DataFrame([{'产品品名': '收纳盒', 'PO号': '380123'}])
        at.run()
        for kind in ['外箱', '内盒', 'ITF']:
            at.checkbox(key=f'chk_{kind}').uncheck()
        at.run()
        self.assertFalse(at.exception)
        self.assertTrue(at.error)
        self.assertFalse(any("数据体检通过" in message.value for message in at.success))
        self.assertTrue(next(b for b in at.button if b.label == '🚀 开始生成').disabled)

    def test_page_smoke_and_stale_batch(self):
        from streamlit.testing.v1 import AppTest
        at=AppTest.from_file(str(Path(__file__).resolve().parents[1]/'app.py')).run()
        self.assertFalse(at.exception)
        at.session_state['input_df']=pd.DataFrame([sample(内盒装量='0')])
        at.run()
        self.assertFalse(at.exception)
        generate=next(b for b in at.button if b.label=='🚀 开始生成')
        self.assertTrue(generate.disabled)
        at.session_state['batch']={'fingerprint':'old'}
        at.run()
        self.assertIsNone(at.session_state['batch'])
        self.assertFalse(at.exception)


class CduStoreTests(unittest.TestCase):
    def test_cloud_storage_selection_and_parameterized_writes(self):
        import cdu_store
        db = MagicMock()
        db.execute.return_value.fetchall.return_value = [('05063638227053', 'Y', 'N')]
        driver = SimpleNamespace(connect=MagicMock(return_value=db))
        with patch.dict(os.environ, {'CDU_DATABASE_URL': 'postgresql://example/db'}), patch.dict(sys.modules, {'psycopg': driver}), patch.object(cdu_store.sqlite3, 'connect') as local:
            self.assertEqual(cdu_store.load_settings(), {'05063638227053': ('Y', 'N')})
            driver.connect.assert_called_with('postgresql://example/db', connect_timeout=10, sslmode='require')
            cdu_store.save_settings(pd.DataFrame([['05063638227053', '', 'Y']], columns=rules.CDU_COLS), inner_only=True)
            sql, values = db.execute.call_args.args
            self.assertIn('VALUES (%s, %s, %s)', sql)
            self.assertNotIn('outer_flag=excluded', sql)
            self.assertEqual(values, ('05063638227053', '', 'Y'))
            local.assert_not_called()
            self.assertEqual(db.commit.call_count, 2)
            self.assertEqual(db.close.call_count, 2)

    def test_cloud_failure_never_falls_back_or_leaks_credentials(self):
        import cdu_store
        secret = 'postgresql://user:secret-password@example/db'
        driver = SimpleNamespace(connect=MagicMock(side_effect=RuntimeError(secret)))
        with patch.dict(os.environ, {'CDU_DATABASE_URL': secret}), patch.dict(sys.modules, {'psycopg': driver}), patch.object(cdu_store.sqlite3, 'connect') as local:
            for action in [cdu_store.load_settings, lambda: cdu_store.save_settings(pd.DataFrame([['05063638227053', '', 'Y']], columns=rules.CDU_COLS))]:
                with self.assertRaises(cdu_store.StorageError) as raised:
                    action()
                self.assertNotIn('secret-password', str(raised.exception))
            local.assert_not_called()

    def test_cloud_failed_write_rolls_back(self):
        import cdu_store
        db = MagicMock()
        db.execute.side_effect = [None, RuntimeError('write failed')]
        driver = SimpleNamespace(connect=MagicMock(return_value=db))
        with patch.dict(os.environ, {'CDU_DATABASE_URL': 'postgresql://example/db'}), patch.dict(sys.modules, {'psycopg': driver}):
            with self.assertRaises(cdu_store.StorageError):
                cdu_store.save_settings(pd.DataFrame([['05063638227053', '', 'N']], columns=rules.CDU_COLS))
            db.commit.assert_not_called()
            db.rollback.assert_called_once()
            db.close.assert_called_once()

    def test_persistence_updates_and_invalid_import_are_atomic(self):
        import cdu_store
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / 'cdu.sqlite3'
            self.assertEqual(cdu_store.load_settings(path), {})
            first, second = '05063638227053', '05063446647500'
            def save(rows, **kwargs):
                cdu_store.save_settings(pd.DataFrame(rows, columns=rules.CDU_COLS), path, **kwargs)
            save([[first, 'Y', 'N'], [second, '', 'Y']])
            save([[first, '', 'Y']], inner_only=True)
            self.assertEqual(cdu_store.load_settings(path), {first: ('Y', 'Y'), second: ('', 'Y')})
            with self.assertRaises(ValueError):
                save([[first, 'N', 'N'], ['invalid', '', 'Y']])
            with self.assertRaises(ValueError):
                save([[first, '', 'N'], [first, '', 'Y']])
            self.assertEqual(cdu_store.load_settings(path)[first], ('Y', 'Y'))


if __name__=='__main__': unittest.main()
