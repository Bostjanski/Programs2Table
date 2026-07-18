import io
import json
import os
import zipfile
import tempfile
import unittest

from openpyxl import load_workbook

from programs2Table import program_extraction, build_workbook_from_programs


class ConverterTests(unittest.TestCase):
    def test_build_workbook_from_programs_creates_xlsx(self):
        programs = [{
            'Position': 1,
            'Name': 'Test program',
            'Cycles': [{
                '__type': 'WashCycle1',
                'Mot': {'M': 60},
                'Inl': {'HW': True, 'CW': False, 'SW': False, 'RW': False, 'B1': False, 'B2': False, 'B3': False, 'L': 3},
                'Dos': {'D01': 1, 'D02': 0, 'D03': 0, 'D04': 0, 'D05': 0, 'D06': 0, 'D07': 0, 'D08': 0, 'D09': 0, 'D10': 0, 'D11': 0, 'D12': 0, 'D13': 0, 'D14': 0, 'D15': 0, 'D16': 0},
                'Heat': {'T': 60},
            }]
        }]

        output = io.BytesIO()
        build_workbook_from_programs(programs, output)
        self.assertGreater(output.tell(), 0)

    def test_build_workbook_from_programs_uses_requested_language(self):
        programs = [{
            'Position': 1,
            'Name': 'Test program',
            'Cycles': [{
                '__type': 'WashCycle1',
                'Mot': {'M': 60},
                'Inl': {'HW': True, 'CW': False, 'SW': False, 'RW': False, 'B1': False, 'B2': False, 'B3': False, 'L': 3},
                'Dos': {'D01': 1, 'D02': 0, 'D03': 0, 'D04': 0, 'D05': 0, 'D06': 0, 'D07': 0, 'D08': 0, 'D09': 0, 'D10': 0, 'D11': 0, 'D12': 0, 'D13': 0, 'D14': 0, 'D15': 0, 'D16': 0},
                'Heat': {'T': 60},
            }]
        }]

        output = io.BytesIO()
        build_workbook_from_programs(programs, output, language='en')
        output.seek(0)
        workbook = load_workbook(output)
        self.assertEqual(workbook.active.cell(row=1, column=3).value, 'Name')
        self.assertEqual(workbook.active.cell(row=1, column=4).value, ' Time')

        output = io.BytesIO()
        programs[0]['Cycles'][0]['__type'] = 'WashCycle1'
        build_workbook_from_programs(programs, output, language='sl')
        output.seek(0)
        workbook = load_workbook(output)
        self.assertEqual(workbook.active.cell(row=2, column=3).value, 'Pranje (MF)')

        output = io.BytesIO()
        build_workbook_from_programs(programs, output, language='de')
        output.seek(0)
        workbook = load_workbook(output)
        self.assertEqual(workbook.active.cell(row=1, column=3).value, 'Name')
        self.assertEqual(workbook.active.cell(row=1, column=4).value, ' Zeit')
        self.assertEqual(workbook.active.cell(row=2, column=3).value, 'Waschen (MF)')

        output = io.BytesIO()
        build_workbook_from_programs(programs, output, language='it')
        output.seek(0)
        workbook = load_workbook(output)
        self.assertEqual(workbook.active.cell(row=1, column=3).value, 'Nome')
        self.assertEqual(workbook.active.cell(row=1, column=4).value, ' Tempo')
        self.assertEqual(workbook.active.cell(row=2, column=3).value, 'Lavaggio (MF)')

        output = io.BytesIO()
        build_workbook_from_programs(programs, output, language='es')
        output.seek(0)
        workbook = load_workbook(output)
        self.assertEqual(workbook.active.cell(row=1, column=3).value, 'Nombre')
        self.assertEqual(workbook.active.cell(row=1, column=4).value, ' Tiempo')
        self.assertEqual(workbook.active.cell(row=2, column=3).value, 'Lavado (MF)')


if __name__ == '__main__':
    unittest.main()
