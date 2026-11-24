import tempfile
import unittest
from unittest.mock import patch
from pathlib import Path
import tkinter as tk

import DCM_DFC_Analyzer as engine
from Customer_DCM_Inspector import (AssessmentStudio, application_directory, assess_inputs,
                                   assessment_findings, export_report_bundle,
                                   parse_pcode_filter, report_output_paths, select_rows)


SAMPLE = '''* Dataset: Project\\Demo
FESTWERT DFES_DTCO.DFC_Test_C
 LANGNAME "Test event"
 WERT 4660
END
FESTWERT DFES_FaultTyp.DFC_Test_C
 WERT 86
END
FESTWERT DFC_CtlMsk.DFC_Test_C
 WERT 3
END
FESTWERT DFES_Cls.DFC_Test_C
 WERT 1
END
FESTWERTEBLOCK DFES_xClsPrio_CA 2
 TEXT "Hidden" "Visible"
END
FESTWERTEBLOCK DINH_FId.DFC_Test_CA 2
 TEXT "FID_A" "FID_B"
END
FESTWERTEBLOCK DINH_Lim.DFC_Test_CA 1
 TEXT "Limit_A"
END
'''


class AssessmentTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.primary = Path(self.temp.name) / 'primary.dcm'
        self.primary.write_text(SAMPLE, encoding='utf-8')

    def test_assessment_and_pairing(self):
        result = engine.analyze(self.primary)
        self.assertEqual(result['rows'][0]['PCode_3Byte'], '0x123456')
        self.assertEqual(result['config_summary_rows'][0]['Control Mask'], '3')
        self.assertEqual(result['config_summary_rows'][0]['Static Priority and Tester Visibility Class'], 'Visible')
        self.assertEqual(result['dinh_rows'][0]['FID Count'], 2)
        self.assertIn('Unpaired DINH', assessment_findings(result)[0][2])

    def test_missing_and_zero_codes(self):
        self.primary.write_text(SAMPLE.replace(' WERT 86', ' WERT invalid'), encoding='utf-8')
        self.assertIn('fault type', assessment_findings(engine.analyze(self.primary))[0][2])
        self.primary.write_text(SAMPLE.replace('4660', '0').replace('WERT 86', 'WERT 0'), encoding='utf-8')
        self.assertEqual(assessment_findings(engine.analyze(self.primary))[0][0], 'Info')

    def test_configuration_lookup_is_case_insensitive(self):
        self.primary.write_text(SAMPLE.replace('DFC_CtlMsk.DFC_Test_C', 'dfc_ctlmsk.dfc_test_c'), encoding='utf-8')
        result = engine.analyze(self.primary)
        self.assertEqual(result['config_summary_rows'][0]['Control Mask'], '3')

    def test_comparison_and_filter(self):
        other = Path(self.temp.name) / 'other.dcm'
        other.write_text(SAMPLE.replace('WERT 3', 'WERT 4'), encoding='utf-8')
        rows = engine.compare_calibrations(self.primary, other)
        values = [tuple(row[key] for key in ('Calibration', 'DCM 1 Value', 'DCM 2 Value', 'Change')) for row in rows]
        self.assertEqual(len(select_rows(values, 'ctlmsk', 'Changed')), 1)
        self.assertEqual(select_rows(values, 'ctlmsk', 'Unchanged'), [])
        self.assertEqual(select_rows(values, status='Added'), [])

    def test_partial_export_inventory_and_all_calibration_comparison(self):
        self.primary.write_text(SAMPLE + '\nFESTWERT Shared_C\n WERT 1\nEND\n', encoding='utf-8')
        other = Path(self.temp.name) / 'partial.dcm'
        other.write_text('FESTWERT Shared_C\n WERT 2.0\nEND\nFESTWERT Extra_C\n WERT 3\nEND\n', encoding='utf-8')
        result = engine.analyze(other)
        self.assertEqual(result['rows'], [])
        self.assertEqual(len(result['calibration_rows']), 2)
        self.assertIn('Not available', result['metadata']['DFC assessment status'])
        outputs = export_report_bundle(Path(self.temp.name), 'html', result, None, None, (other, None))
        document = outputs[0].read_text(encoding='utf-8')
        self.assertIn('Shared_C', document)
        self.assertIn('DFC assessment unavailable', document)
        rows = {row['Calibration']: row for row in engine.compare_calibrations(self.primary, other, 'All calibrations')}
        self.assertEqual(rows['Shared_C']['Change'], 'Value/content changed')
        self.assertEqual(rows['Extra_C']['Change'], 'Only in DCM 2')
        self.assertEqual(rows['DFES_DTCO.DFC_Test_C']['Change'], 'Only in DCM 1')
        values = [tuple(row[key] for key in ('Calibration', 'DCM 1 Value', 'DCM 2 Value', 'Change')) for row in rows.values()]
        self.assertEqual(len(select_rows(values, status='Common labels')), 1)
        self.assertEqual(len(select_rows(values, status='Value changes only')), 1)
        self.assertEqual(len(select_rows(values, status='Only in DCM 2')), 1)
        primary_result, secondary, compared, paths = assess_inputs(self.primary, other)
        self.assertEqual(primary_result['comparison_context']['Scope'], 'All calibrations')
        self.assertEqual(primary_result['comparison_context']['Shared labels'], 1)
        self.assertEqual(len(compared), len(rows))

    def test_comparison_ignores_numeric_format_and_line_wrapping(self):
        self.primary.write_text('FESTWERTEBLOCK DFC_Array_CA 3\n WERT 1 2 3\nEND\n', encoding='utf-8')
        other = Path(self.temp.name) / 'other.dcm'
        other.write_text('FESTWERTEBLOCK DFC_Array_CA 3\n WERT 1.0 2e0\n WERT 3.000\nEND\n', encoding='utf-8')
        self.assertEqual(engine.compare_calibrations(self.primary, other)[0]['Change'], 'No change')
        self.primary.write_text('FESTWERT DFC_Text_C\n TEXT "A  B"\nEND\n', encoding='utf-8')
        other.write_text('FESTWERT DFC_Text_C\n TEXT "A B"\nEND\n', encoding='utf-8')
        self.assertEqual(engine.compare_calibrations(self.primary, other)[0]['Change'], 'Value/content changed')

    def test_declared_encoding(self):
        self.primary.write_bytes(('* encoding="euc-kr"\n' + '\uc9c4\ub2e8').encode('euc-kr'))
        self.assertIn('\uc9c4\ub2e8', engine.read_text(self.primary))

    def test_reports(self):
        result = engine.analyze(self.primary)
        html_path = Path(self.temp.name) / 'report.html'
        engine.write_html(result, html_path)
        self.assertIn('0x123456', html_path.read_text(encoding='utf-8'))
        if engine.Workbook is not None:
            from openpyxl import load_workbook
            excel_path = Path(self.temp.name) / 'report.xlsx'
            engine.write_excel(result, excel_path)
            workbook = load_workbook(excel_path)
            self.assertEqual(len(workbook.sheetnames), 5)
            self.assertEqual(workbook['Calibration Inventory'].max_row, len(result['calibration_rows']) + 3)
            self.assertEqual(workbook['DFC Overview']['E4'].value, '0x123456')
            workbook.close()

    def test_exact_pcode_filters(self):
        rows = [('DFC_A', 'mentions 0x013301', '', '', '0x013300'),
                ('DFC_B', '', '', '', '0x013301'),
                ('DFC_C', '', '', '', '0xC12345'),
                ('DFC_D', '', '', '', '')]
        self.assertEqual(select_rows(rows, pcodes='0x013301'), [rows[1]])
        self.assertEqual(select_rows(rows, pcodes='013300'), [rows[0]])
        self.assertEqual(select_rows(rows, pcodes='p0133'), rows[:2])
        self.assertEqual(select_rows(rows, pcodes='P013301; u012345'), rows[1:3])
        self.assertEqual(select_rows(rows, query='DFC_A', pcodes='P0133'), [rows[0]])
        self.assertEqual(select_rows(rows, pcodes='0000'), [])
        self.assertEqual(parse_pcode_filter('C0123 B0123 U0123'), {'4123', '8123', 'C123'})
        self.assertEqual(select_rows(rows, pcodes=''), rows)
        for invalid in ('P4133', '013', '0xZZZZZZ', 'P0133,invalid'):
            with self.subTest(invalid=invalid), self.assertRaises(ValueError):
                select_rows(rows, pcodes=invalid)

    def test_tool_relative_report_directory(self):
        self.assertEqual(application_directory(), Path(__file__).resolve().parent)
        with patch('Customer_DCM_Inspector.sys.frozen', True, create=True), patch(
                'Customer_DCM_Inspector.sys.executable', str(Path(self.temp.name) / 'studio.exe')):
            self.assertEqual(application_directory(), Path(self.temp.name).resolve())

    def test_two_assessments_and_filtered_comparison_exports(self):
        other = Path(self.temp.name) / 'other.dcm'
        other.write_text(SAMPLE.replace('4660', '4661'), encoding='utf-8')
        result, secondary, rows, paths = assess_inputs(self.primary, other)
        self.assertEqual(result['rows'][0]['PCode_3Byte'], '0x123456')
        self.assertEqual(secondary['rows'][0]['PCode_3Byte'], '0x123556')
        values = [tuple(row[key] for key in ('Calibration', 'DCM 1 Value', 'DCM 2 Value', 'Change')) for row in rows]
        differences = select_rows(values, status='Differences only')
        self.assertEqual(len(differences), 1)
        self.assertEqual(len(select_rows(values, status='Value changes only')), 1)
        selected = [dict(zip(('Calibration', 'DCM 1 Value', 'DCM 2 Value', 'Change'), row)) for row in differences]
        for extension in ('html', 'xlsx') if engine.Workbook is not None else ('html',):
            outputs = export_report_bundle(Path(self.temp.name) / 'reports', extension,
                                           result, secondary, selected, paths)
            self.assertEqual(len(outputs), 3)
            self.assertTrue(all(path.is_file() for path in outputs))
            if extension == 'html':
                self.assertIn('0x123456', outputs[0].read_text(encoding='utf-8'))
                self.assertIn('0x123556', outputs[1].read_text(encoding='utf-8'))
                self.assertNotIn('<td>No change</td>', outputs[2].read_text(encoding='utf-8'))
            else:
                from openpyxl import load_workbook
                workbook = load_workbook(outputs[2])
                self.assertEqual(workbook.active.max_row, 4)
                workbook.close()
        collisions = report_output_paths(Path(self.temp.name), self.primary,
                                         self.primary.parent / 'other' / self.primary.name, 'html')
        self.assertEqual(len(set(collisions)), 3)

    def test_gui_population_sorting_and_paging(self):
        root = tk.Tk()
        root.withdraw()
        app = AssessmentStudio(root)
        self.addCleanup(root.destroy)
        app.display_result((engine.analyze(self.primary), None, None, (self.primary, None)))
        self.assertEqual(Path(app.output_path.get()), application_directory() / 'reports')
        self.assertGreater(app.header_icon.width(), 0)
        self.assertEqual(app.views['comparison'].status.get(), 'Value changes only')
        self.assertEqual(len(app.views['inventory'].rows), 7)
        self.assertEqual(len(app.views['overview'].rows), 1)
        self.assertEqual(len(app.views['parameters'].rows), 4)
        view = app.views['dinh']
        view.tree.selection_set('0')
        view.show_detail()
        self.assertIn('FID_B', view.detail.get('1.0', 'end'))
        view = app.views['overview']
        view.pcodes.set('P1234')
        view.refresh()
        self.assertEqual(len(view.filtered), 1)
        view.pcodes.set('0x123400')
        view.refresh()
        self.assertEqual(view.filtered, [])
        view.pcodes.set('invalid')
        view.refresh()
        self.assertTrue(view.filter_error.get())
        view.clear_filters()
        self.assertEqual(len(view.filtered), 1)
        self.assertEqual(view.filter_error.get(), '')
        view.set_rows([(str(index), '', '', '', '') for index in range(600)])
        self.assertEqual(len(view.tree.get_children()), 250)
        view.move(1)
        self.assertEqual(view.page, 1)
        view.sort(0)
        self.assertEqual(view.filtered[0][0], '0')
        view.sort(0)
        self.assertEqual(view.filtered[0][0], '599')
        app.root.after_cancel(app.poll_id)


if __name__ == '__main__':
    unittest.main()