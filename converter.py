import glob
import io
import json
import os
import sys
import zipfile

import openpyxl as op
import openpyxl.styles as excel_styl


class program_extraction:
    def __init__(self, path: str = None):
        self.cikli = (
            '',
            'Pranje',
            'pranje',
            'Ohlajevanje',
            'Ozemanje',
            'Izpiranje',
            'Razstresanje',
        )
        if path is None:
            self.path = os.path.dirname(os.path.abspath(__file__))
        else:
            self.path = path

    def find_programs(self):
        programs = []
        if os.path.exists(self.path):
            for program in sorted(glob.glob(os.path.join(self.path, 'pr*.j'))):
                programs.append(program)
        return programs

    def save_programs_zip(self, program_files, zip_name: str = 'programs.zip'):
        zip_path = os.path.join(self.path, zip_name)
        with zipfile.ZipFile(zip_path, 'w', compression=zipfile.ZIP_DEFLATED) as zf:
            for program_file in program_files:
                zf.write(program_file, arcname=os.path.basename(program_file))
        return zip_path


def border_type(border_style='thin', color='000000'):
    border_type_value = excel_styl.Side(border_style=border_style, color=color)
    border = excel_styl.Border(
        left=border_type_value,
        right=border_type_value,
        top=border_type_value,
        bottom=border_type_value,
        diagonal=border_type_value,
        diagonal_direction=0,
        outline=border_type_value,
        vertical=border_type_value,
        horizontal=border_type_value,
    )
    return border


def load_programs_from_directory(path):
    programs = []
    if not os.path.exists(path):
        return programs
    for program_path in sorted(glob.glob(os.path.join(path, 'pr*.j'))):
        with open(program_path, encoding='utf-8') as handle:
            programs.append(json.load(handle))
    return programs


def load_programs_from_zip(zip_file):
    programs = []
    with zipfile.ZipFile(zip_file) as zf:
        for name in zf.namelist():
            if name.lower().startswith('pr') and name.lower().endswith('.j'):
                with zf.open(name) as handle:
                    programs.append(json.loads(handle.read().decode('utf-8')))
    return programs


def build_workbook_from_programs(programs, output=None, base_name='programs', language='sl'):
    english = {
        'name': 'Name',
        'time': 'Time',
        'water': 'Water',
        'liters_per_kg': 'L / kg',
        'temp': '°C',
        'dosage': 'Dosage',
        'drain': 'Drain',
        'wash_mf': 'Wash (MF)',
        'wash_wmf': 'Wash (WMF)',
        'cool_cdf': 'Cooling (CDF)',
        'rinse_rf': 'Rinse (RF)',
        'neutralize_ef': 'Spin (SF)',
        'distribute_sf': 'Distribution (SF)',
    }
    slovenian = {
        'name': 'Naziv',
        'time': 'Čas',
        'water': 'Voda',
        'liters_per_kg': 'L / kg',
        'temp': '°C',
        'dosage': 'Doziranje',
        'drain': 'Izpust',
        'wash_mf': 'Pranje (MF)',
        'wash_wmf': 'Pranje (WMF)',
        'cool_cdf': 'Ohlajevanje (CDF)',
        'rinse_rf': 'Izpiranje (RF)',
        'neutralize_ef': 'Ožemanje (SF)',
        'distribute_sf': 'Razstresanje (SF)',
    }
    normalized_language = (language or 'sl').strip().lower()
    translations = {
        'en': english,
        'de': {
            'name': 'Name',
            'time': 'Zeit',
            'water': 'Wasser',
            'liters_per_kg': 'L / kg',
            'temp': '°C',
            'dosage': 'Dosierung',
            'drain': 'Abfluss',
            'wash_mf': 'Waschen (MF)',
            'wash_wmf': 'Waschen (WMF)',
            'cool_cdf': 'Kühlen (CDF)',
            'rinse_rf': 'Spülen (RF)',
            'neutralize_ef': 'Drehen (SF)',
            'distribute_sf': 'Verteilen (SF)',
        },
        'it': {
            'name': 'Nome',
            'time': 'Tempo',
            'water': 'Acqua',
            'liters_per_kg': 'L / kg',
            'temp': '°C',
            'dosage': 'Dosaggio',
            'drain': 'Scarico',
            'wash_mf': 'Lavaggio (MF)',
            'wash_wmf': 'Lavaggio (WMF)',
            'cool_cdf': 'Raffreddamento (CDF)',
            'rinse_rf': 'Risciacquo (RF)',
            'neutralize_ef': 'Giri (SF)',
            'distribute_sf': 'Distribuzione (SF)',
        },
        'es': {
            'name': 'Nombre',
            'time': 'Tiempo',
            'water': 'Agua',
            'liters_per_kg': 'L / kg',
            'temp': '°C',
            'dosage': 'Dosificación',
            'drain': 'Drenaje',
            'wash_mf': 'Lavado (MF)',
            'wash_wmf': 'Lavado (WMF)',
            'cool_cdf': 'Enfriamiento (CDF)',
            'rinse_rf': 'Aclarado (RF)',
            'neutralize_ef': 'Giro (SF)',
            'distribute_sf': 'Distribución (SF)',
        },
        'sl': slovenian,
    }
    lang = translations.get(normalized_language, english)

    phase_color = [
        excel_styl.PatternFill(start_color='FFFFFF', end_color='FFFFFF', fill_type='solid'),
        excel_styl.PatternFill(start_color='fccaca', end_color='fccaca', fill_type='solid'),
        excel_styl.PatternFill(start_color='f7baf7', end_color='f7baf7', fill_type='solid'),
        excel_styl.PatternFill(start_color='b4d2fa', end_color='b4d2fa', fill_type='solid'),
        excel_styl.PatternFill(start_color='bbfbfc', end_color='bbfbfc', fill_type='solid'),
        excel_styl.PatternFill(start_color='faf8b4', end_color='faf8b4', fill_type='solid'),
        excel_styl.PatternFill(start_color='bdc3fc', end_color='bdc3fc', fill_type='solid'),
    ]

    wb = op.Workbook()
    sheet = wb.active
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
    sheet.print_options.horizontalCentered = False
    sheet.print_options.verticalCentered = False
    sheet.print_title_rows = '1:1'
    sheet.page_margins.left = 0.6
    sheet.page_margins.right = 0.4
    sheet.page_margins.top = 0.4
    sheet.page_margins.bottom = 0.4
    sheet.page_margins.header = 0.0
    sheet.page_margins.footer = 0.0
    sheet.page_setup.fitToWidth = 0
    sheet.page_setup.fitToHeight = 1

    program_definition = [
        lang['name'],
        f' {lang["time"]}',
        lang['water'],
        lang['liters_per_kg'],
        lang['temp'],
        ' D1',
        ' D2',
        ' D3',
        ' D4',
        ' D5',
        ' D6',
        ' D7',
        ' D8',
        ' D9',
        ' D10',
        ' D11',
        ' D12',
        ' D13',
        ' D14',
        ' D15',
        ' D16',
        f' {lang["drain"]}',
    ]
    for num, prog_def in enumerate(program_definition):
        sheet.cell(row=1, column=num + 3).value = prog_def
        if 8 <= num <= 20:
            sheet.column_dimensions[op.utils.get_column_letter(num + 3)].hidden = True

    cell = sheet.cell(row=1, column=2)
    cell.border = border_type(border_style='medium')
    for col in range(3, 25):
        cell = sheet.cell(row=1, column=col)
        cell.border = border_type(border_style='medium')
        cell.font = excel_styl.Font(bold=True)
        cell.alignment = excel_styl.Alignment(horizontal='center', vertical='center', wrapText=False)

    cikli = (
        '',
        lang['wash_mf'],
        lang['wash_wmf'],
        lang['cool_cdf'],
        lang['neutralize_ef'],
        lang['distribute_sf'],
        lang['rinse_rf'],
    )

    delta_row = 2
    for prg in programs:
        for num, cycles in enumerate(prg['Cycles']):
            column_no = 3
            while column_no <= 24:
                sheet.cell(row=num + delta_row, column=column_no).fill = phase_color[int(str(cycles['__type'])[-1])]
                sheet.cell(row=num + delta_row, column=column_no).font = excel_styl.Font(size='9')
                sheet.cell(row=num + delta_row, column=column_no).border = border_type()
                column_no += 1

            sheet.cell(row=num + delta_row, column=3).value = cikli[int(str(cycles['__type'])[-1])]
            sheet.cell(row=num + delta_row, column=4).value = (
                str(int(cycles['Mot']['M'] / 60)).zfill(2) + ':' + str(int(cycles['Mot']['M'] % 60)).zfill(2)
            ) if 'Mot' in cycles else ''

            if 'Inl' in cycles:
                sheet.cell(row=num + delta_row, column=5).value = (
                    ('H' if cycles['Inl']['HW'] else '')
                    + ('; C' if cycles['Inl']['CW'] and cycles['Inl']['HW'] else 'C' if cycles['Inl']['CW'] and not cycles['Inl']['HW'] else '')
                    + ('; S' if cycles['Inl']['SW'] and (cycles['Inl']['CW'] or cycles['Inl']['HW']) else 'S' if cycles['Inl']['SW'] and not (cycles['Inl']['CW'] or cycles['Inl']['HW']) else '')
                    + ('; R' if cycles['Inl']['RW'] and (cycles['Inl']['SW'] or cycles['Inl']['CW'] or cycles['Inl']['HW']) else 'R' if cycles['Inl']['RW'] and not (cycles['Inl']['SW'] or cycles['Inl']['CW'] or cycles['Inl']['HW']) else '')
                    + ('; B1' if cycles['Inl']['B1'] and (cycles['Inl']['RW'] or cycles['Inl']['SW'] or cycles['Inl']['CW'] or cycles['Inl']['HW']) else 'B1' if cycles['Inl']['B1'] and not (cycles['Inl']['RW'] or cycles['Inl']['SW'] or cycles['Inl']['CW'] or cycles['Inl']['HW']) else '')
                    + ('; B2' if cycles['Inl']['B2'] and (cycles['Inl']['B1'] or cycles['Inl']['RW'] or cycles['Inl']['SW'] or cycles['Inl']['CW'] or cycles['Inl']['HW']) else 'B2' if cycles['Inl']['B2'] and not (cycles['Inl']['B1'] or cycles['Inl']['RW'] or cycles['Inl']['SW'] or cycles['Inl']['CW'] or cycles['Inl']['HW']) else '')
                    + ('; B3' if cycles['Inl']['B3'] and (cycles['Inl']['B2'] or cycles['Inl']['B1'] or cycles['Inl']['RW'] or cycles['Inl']['SW'] or cycles['Inl']['CW'] or cycles['Inl']['HW']) else 'B3' if cycles['Inl']['B3'] and not (cycles['Inl']['B2'] or cycles['Inl']['B1'] or cycles['Inl']['RW'] or cycles['Inl']['SW'] or cycles['Inl']['CW'] or cycles['Inl']['HW']) else '')
                )
            elif 'Cool' in cycles:
                sheet.cell(row=num + delta_row, column=5).value = 'C' if cycles['Cool']['CW'] == 1 else 'S' if cycles['Cool']['CW'] == 2 else 'R' if cycles['Cool']['CW'] == 3 else 'ERROR'
            elif 'WatM' in cycles:
                sheet.cell(row=num + delta_row, column=5).value = 'H; ' + ('C' if cycles['WatM']['CW'] == 1 else 'S' if cycles['WatM']['CW'] == 2 else 'R' if cycles['WatM']['CW'] == 3 else 'ERROR')

            if 'Inl' in cycles:
                sheet.cell(row=num + delta_row, column=6).value = str(cycles['Inl']['L'])
            elif 'WatM' in cycles:
                sheet.cell(row=num + delta_row, column=6).value = str(cycles['WatM']['L'])
            elif 'Cool' in cycles:
                sheet.cell(row=num + delta_row, column=6).value = r'Δ ' + str(int(cycles['Cool']['L'])) + ' cm'

            if 'Heat' in cycles:
                sheet.cell(row=num + delta_row, column=7).value = str(int(cycles['Heat']['T']))
            elif 'Cool' in cycles:
                sheet.cell(row=num + delta_row, column=7).value = str(int(cycles['Cool']['T']))
            elif 'WatM' in cycles:
                sheet.cell(row=num + delta_row, column=7).value = str(int(cycles['WatM']['T']))
            else:
                sheet.cell(row=num + delta_row, column=7).value = ''

            sheet.cell(row=num + delta_row, column=8).value = str(cycles['Dos']['D01']) if 'Dos' in cycles and 0 < cycles['Dos']['D01'] else ''
            if sheet.cell(row=num + delta_row, column=8).value != '':
                sheet.column_dimensions['H'].hidden = False
            sheet.cell(row=num + delta_row, column=9).value = str(cycles['Dos']['D02']) if 'Dos' in cycles and 0 < cycles['Dos']['D02'] else ''
            if sheet.cell(row=num + delta_row, column=9).value != '':
                sheet.column_dimensions['I'].hidden = False
            sheet.cell(row=num + delta_row, column=10).value = str(cycles['Dos']['D03']) if 'Dos' in cycles and 0 < cycles['Dos']['D03'] else ''
            if sheet.cell(row=num + delta_row, column=10).value != '':
                sheet.column_dimensions['J'].hidden = False
            sheet.cell(row=num + delta_row, column=11).value = str(cycles['Dos']['D04']) if 'Dos' in cycles and 0 < cycles['Dos']['D04'] else ''
            if sheet.cell(row=num + delta_row, column=11).value != '':
                sheet.column_dimensions['K'].hidden = False
            sheet.cell(row=num + delta_row, column=12).value = str(cycles['Dos']['D05']) if 'Dos' in cycles and 0 < cycles['Dos']['D05'] else ''
            if sheet.cell(row=num + delta_row, column=12).value != '':
                sheet.column_dimensions['L'].hidden = False
            sheet.cell(row=num + delta_row, column=13).value = str(cycles['Dos']['D06']) if 'Dos' in cycles and 0 < cycles['Dos']['D06'] else ''
            if sheet.cell(row=num + delta_row, column=13).value != '':
                sheet.column_dimensions['M'].hidden = False
            sheet.cell(row=num + delta_row, column=14).value = str(cycles['Dos']['D07']) if 'Dos' in cycles and 0 < cycles['Dos']['D07'] else ''
            if sheet.cell(row=num + delta_row, column=14).value != '':
                sheet.column_dimensions['N'].hidden = False
            sheet.cell(row=num + delta_row, column=15).value = str(cycles['Dos']['D08']) if 'Dos' in cycles and 0 < cycles['Dos']['D08'] else ''
            if sheet.cell(row=num + delta_row, column=15).value != '':
                sheet.column_dimensions['O'].hidden = False
            sheet.cell(row=num + delta_row, column=16).value = str(cycles['Dos']['D09']) if 'Dos' in cycles and 0 < cycles['Dos']['D09'] else ''
            if sheet.cell(row=num + delta_row, column=16).value != '':
                sheet.column_dimensions['P'].hidden = False
            sheet.cell(row=num + delta_row, column=17).value = str(cycles['Dos']['D10']) if 'Dos' in cycles and 0 < cycles['Dos']['D10'] else ''
            if sheet.cell(row=num + delta_row, column=17).value != '':
                sheet.column_dimensions['Q'].hidden = False
            sheet.cell(row=num + delta_row, column=18).value = str(cycles['Dos']['D11']) if 'Dos' in cycles and 0 < cycles['Dos']['D11'] else ''
            if sheet.cell(row=num + delta_row, column=18).value != '':
                sheet.column_dimensions['R'].hidden = False
            sheet.cell(row=num + delta_row, column=19).value = str(cycles['Dos']['D12']) if 'Dos' in cycles and 0 < cycles['Dos']['D12'] else ''
            if sheet.cell(row=num + delta_row, column=19).value != '':
                sheet.column_dimensions['S'].hidden = False
            sheet.cell(row=num + delta_row, column=20).value = str(cycles['Dos']['D13']) if 'Dos' in cycles and 0 < cycles['Dos']['D13'] else ''
            if sheet.cell(row=num + delta_row, column=20).value != '':
                sheet.column_dimensions['T'].hidden = False
            sheet.cell(row=num + delta_row, column=21).value = str(cycles['Dos']['D14']) if 'Dos' in cycles and 0 < cycles['Dos']['D14'] else ''
            if sheet.cell(row=num + delta_row, column=21).value != '':
                sheet.column_dimensions['U'].hidden = False
            sheet.cell(row=num + delta_row, column=22).value = str(cycles['Dos']['D15']) if 'Dos' in cycles and 0 < cycles['Dos']['D15'] else ''
            if sheet.cell(row=num + delta_row, column=22).value != '':
                sheet.column_dimensions['V'].hidden = False
            sheet.cell(row=num + delta_row, column=23).value = str(cycles['Dos']['D16']) if 'Dos' in cycles and 0 < cycles['Dos']['D16'] else ''
            if sheet.cell(row=num + delta_row, column=23).value != '':
                sheet.column_dimensions['W'].hidden = False

            if 'Centr' in cycles:
                sheet.cell(row=num + delta_row, column=24).value = (
                    str(int(cycles['Centr']['T'] / 60)).zfill(2) + ':' + str(int(cycles['Centr']['T'] % 60)).zfill(2) + ' @ ' + str(cycles['Centr']['R'])
                )
            elif 'Outl' in cycles:
                sheet.cell(row=num + delta_row, column=24).value = (
                    str(int(cycles['Outl']['T'] / 60)).zfill(2)
                    + ':' + str(int(cycles['Outl']['T'] % 60)).zfill(2)
                    + ' @ ' + str(cycles['Outl'].get('R2', ''))
                    if cycles['Outl'].get('PO') else 'NA'
                )
            else:
                sheet.cell(row=num + delta_row, column=24).value = 'NA'

        sheet.merge_cells('B' + str(delta_row) + ':B' + str(len(prg['Cycles']) + delta_row - 1))
        sheet['B' + str(delta_row)] = str(prg['Position']) + '\n' + prg['Name']
        sheet['B' + str(delta_row)].alignment = excel_styl.Alignment(textRotation=0, wrapText=True, horizontal='center', vertical='center')
        sheet['B' + str(delta_row)].font = excel_styl.Font(bold=True)
        for row in sheet['B' + str(delta_row) + ':B' + str(len(prg['Cycles']) + delta_row - 1)]:
            for cell in row:
                cell.border = border_type(border_style='thick')

        delta_row = delta_row + len(prg['Cycles'])

    sheet.merge_cells('A1:A' + str(delta_row - 1))
    sheet.print_area = 'A1:X' + str(delta_row - 1)
    sheet['A1'] = base_name
    sheet['A1'].alignment = excel_styl.Alignment(textRotation=90, wrapText=True, horizontal='center', vertical='center')
    sheet['A1'].font = excel_styl.Font(bold=True, size='20')

    for row in sheet['A1:A' + str(delta_row - 1)]:
        for cell in row:
            cell.border = border_type(border_style='thick')

    sheet.print_options.horizontalCentered = True
    sheet.print_options.verticalCentered = True
    sheet.column_dimensions['A'].width = 5
    sheet.column_dimensions['B'].width = 15
    sheet.column_dimensions['C'].width = 15
    sheet.column_dimensions['D'].width = 8
    sheet.column_dimensions['E'].width = 6
    sheet.column_dimensions['F'].width = 6
    sheet.column_dimensions['G'].width = 5
    sheet.column_dimensions['H'].width = 4
    sheet.column_dimensions['I'].width = 4
    sheet.column_dimensions['J'].width = 4
    sheet.column_dimensions['K'].width = 4
    sheet.column_dimensions['L'].width = 4
    sheet.column_dimensions['M'].width = 4
    sheet.column_dimensions['N'].width = 4
    sheet.column_dimensions['O'].width = 4
    sheet.column_dimensions['P'].width = 4
    sheet.column_dimensions['Q'].width = 4
    sheet.column_dimensions['R'].width = 4
    sheet.column_dimensions['S'].width = 4
    sheet.column_dimensions['T'].width = 4
    sheet.column_dimensions['U'].width = 4
    sheet.column_dimensions['V'].width = 4
    sheet.column_dimensions['W'].width = 4
    sheet.column_dimensions['X'].width = 12

    if output is None:
        output = io.BytesIO()
    wb.save(output)
    wb.close()
    return output


def convert_zip_to_xlsx(zip_file, base_name='programs'):
    programs = load_programs_from_zip(zip_file)
    output = build_workbook_from_programs(programs, base_name=base_name)
    return output.getvalue()


def main():
    prog_ext = program_extraction()
    programs_path = prog_ext.find_programs()
    programs = []
    zip_name = 'programs.zip'
    if len(sys.argv) > 1 and sys.argv[1].strip():
        zip_name = sys.argv[1].strip()
        if not zip_name.lower().endswith('.zip'):
            zip_name += '.zip'
        zip_name = os.path.basename(zip_name)
    base_name = os.path.splitext(zip_name)[0]

    zip_path = os.path.join(prog_ext.path, zip_name)
    if programs_path:
        for prog in programs_path:
            with open(prog, encoding='utf-8') as handle:
                programs.append(json.load(handle))
        zip_path = prog_ext.save_programs_zip(programs_path, zip_name=zip_name)
        print(f'Program files zipped to: {zip_path}')
    elif os.path.exists(zip_path):
        with open(zip_path, 'rb') as handle:
            programs = load_programs_from_zip(handle)
        print(f'Read {len(programs)} program files from zip: {zip_path}')
    else:
        print('there are no programs')

    excel_path = os.path.join(prog_ext.path, f'{base_name}.xlsx')
    with open(excel_path, 'wb') as handle:
        handle.write(convert_zip_to_xlsx(open(zip_path, 'rb'), base_name=base_name))
    print(f'Excel file saved as: {excel_path}')


if __name__ == '__main__':
    main()
