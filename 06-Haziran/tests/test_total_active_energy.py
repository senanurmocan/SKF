import contextlib
import io

import openpyxl
import pytest

from extract_and_compare import read_excel_content, resolve_column_indices, save_to_excel
from new_mapping_parser import apply_note_rules, parse_mapping_file


@pytest.mark.parametrize(('marker', 'source_column', 'expected'), [
    ('TOPLAYIP', None, 110),
    ('Genel Toplam', 'D', 125),
])
def test_total_energy_uses_configured_source(tmp_path, marker, source_column, expected):
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = 'Başlıklar'
    headers = ['Dağıtım Bölgesi'] + [None] * 34
    headers[19] = 'Toplam Aktif Enerji Tüketim (kWh)'
    sheet.append(headers)
    row = [None] * 35
    row[0:3] = ['Test Bölgesi', 'ETSO', 'A']
    row[15:21] = ['Aktif T0', 'B', 'Trafo', 'C', marker, source_column]
    row[21:23] = ['Dağıtım', 'E']
    sheet.append(row)
    path = tmp_path / 'mapping.xlsx'
    workbook.save(path)
    with contextlib.redirect_stdout(io.StringIO()):
        mapping = parse_mapping_file(path)
    region = mapping['regions']['Test Bölgesi']
    region['region_name'] = 'Test Bölgesi'
    region['rules'] = apply_note_rules(mapping, 'Test Bölgesi')
    assert region['dagitim_bedeli_index'] == 4

    source = openpyxl.Workbook()
    source.active.append(['ETSO', 'Aktif T0', 'Trafo', 'Genel Toplam', 'Dağıtım'])
    source.active.append(['123', 100, 10, 125, 20])
    rows = read_excel_content({'type': 'xlsx', 'workbook': source}, region, region_name='Test Bölgesi')
    assert rows[0]['Aktif Enerji T0'] == 100
    assert rows[0]['Trafo Kaybı'] == 10
    assert rows[0]['Aktif Enerji Tüketim (kWh)'] == expected
    assert rows[0]['Dağıtım Bedeli(TL)'] == 20


def test_total_energy_uses_configured_column_when_header_is_duplicated():
    mapping = {'toplam_aktif_enerji': 'Toplam', 'toplam_aktif_enerji_index': 3}
    indices = resolve_column_indices(['ETSO', 'Toplam', 'T0', 'Başka başlık'], mapping)
    assert indices['toplam_aktif_enerji'] == 3


def test_akdeniz_total_comes_from_ab_not_t0_column_x(tmp_path):
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = 'Başlıklar'
    headers = ['Dağıtım Bölgesi'] + [None] * 34
    headers[19] = 'Toplam Aktif Enerji Tüketim (kWh)'
    sheet.append(headers)
    mapping_row = [None] * 35
    mapping_row[0:3] = ['Akdeniz EDAŞ', 'ETSO', 'A']
    mapping_row[15:21] = ['T0_Kwh', 'X', 'T0_Trafo_Kaybi_Kwh', 'AC',
                          'Aktif_Tuketim+Trafo_Kaybi_Kwh', 'AB']
    sheet.append(mapping_row)
    path = tmp_path / 'mapping.xlsx'
    workbook.save(path)
    with contextlib.redirect_stdout(io.StringIO()):
        mapping = parse_mapping_file(path)
    region = mapping['regions']['Akdeniz EDAŞ']
    region['region_name'] = 'Akdeniz EDAŞ'
    region['rules'] = apply_note_rules(mapping, 'Akdeniz EDAŞ')

    source = openpyxl.Workbook()
    source_headers = [None] * 29
    source_headers[0], source_headers[23], source_headers[27], source_headers[28] = (
        'ETSO', 'T0_Kwh', 'Aktif_Tuketim+Trafo_Kaybi_Kwh', 'T0_Trafo_Kaybi_Kwh')
    source_row = [None] * 29
    source_row[0], source_row[23], source_row[27], source_row[28] = (
        '40Z0000000031342', 25732.7, 26294.3, 561.6)
    source.active.append(source_headers)
    source.active.append(source_row)
    rows = read_excel_content({'type': 'xlsx', 'workbook': source}, region, region_name='Akdeniz EDAŞ')
    assert rows[0]['Aktif Enerji T0'] == 25732.7
    assert rows[0]['Aktif Enerji Tüketim (kWh)'] == 26294.3


def test_blank_transformer_loss_is_zero_with_consistent_energy_formats(tmp_path):
    path = tmp_path / 'report.xlsx'
    save_to_excel([{'Aktif Enerji T0': 10, 'Trafo Kaybı': None,
                    'Aktif Enerji Tüketim (kWh)': 10}], str(path))
    sheet = openpyxl.load_workbook(path).active
    assert sheet['K2'].value == 0
    assert sheet['J2'].number_format == sheet['K2'].number_format == sheet['L2'].number_format


def test_detail_styles_match_comparison_without_changing_values_or_formats():
    from app import style_like_comparison
    from openpyxl.styles import PatternFill

    book = openpyxl.Workbook()
    sheet = book.active
    sheet.append(['Bölge', 'ETSO', 'Müşteri', 'Tüketim'])
    sheet.append(['A', '123', 'Firma', 42.5])
    sheet['D2'].number_format = '#,##0.00'
    sheet['D2'].fill = PatternFill(fill_type='solid', fgColor='F3F6FA')
    style_like_comparison(sheet)
    assert sheet['A1'].fill.fgColor.rgb[-6:] == 'D9D9D9'
    assert all(cell.fill.patternType is None for cell in sheet[2])
    assert sheet['D2'].value == 42.5
    assert sheet['D2'].number_format == '#,##0.00'
    assert sheet.freeze_panes == 'D2'


@pytest.mark.parametrize('is_region_summary', [False, True])
def test_comparison_uses_distribution_total_and_yellow_difference_header(is_region_summary):
    from app import add_invoice_distribution_comparison_worksheet

    book = openpyxl.Workbook()
    detail = book.active
    detail.title = 'Dağıtımın Kestiği'
    invoice = book.create_sheet('Fatura')
    headers = ['Dağıtım Şirketi', 'ETSO', 'Müşteri', 'Tarife Grubu', 'Terim Tipi',
               'Bağlantı Tipi', 'Aktif Enerji Tüketim (kWh)', 'Dağıtım Bedeli (TL)',
               'Güç Bedeli (TL)', 'Güç Aşım Bedeli (TL)', 'Reaktif Bedel (TL)', 'Durum']
    row = ['A', '123', 'Firma', 'Ticarethane', 'Tek Terim', 'AG', 10, 20, 0, 0, 0, 'kesin']
    invoice.append(headers)
    invoice.append(row)
    detail.append(headers + ['Toplam Aktif Enerji Tüketim (kWh)'])
    detail_row = row.copy()
    detail_row[4] = 'Çift Terim'
    detail.append(detail_row + [125])
    result = add_invoice_distribution_comparison_worksheet(
        book, ['Fatura'], region_summary_sheet_names={'Fatura'} if is_region_summary else set()
    )
    sheet = book[result['reconciliation_sheet_name']]
    columns = {cell.value: cell.column for cell in sheet[1]}
    assert sheet.cell(2, columns['Aktif Enerji Tüketim (kWh) Dağıtım']).value == 125
    assert sheet.freeze_panes == 'D2'
    assert all(cell.fill.patternType is None for cell in sheet[2])
    tariff_letter = openpyxl.utils.get_column_letter(columns['Tarife Grubu Dağıtım'])
    assert sheet.column_dimensions[tariff_letter].hidden is (not is_region_summary)
    difference = sheet.cell(1, columns['Dağıtım - Bizim Kestiğimiz Aktif Tüketim Farkı (kWh)'])
    assert difference.fill.fgColor.rgb[-6:] == 'FFD966'


@pytest.mark.parametrize("is_region_summary", [False, True])
def test_summary_transformer_loss_only_compares_regional_data(tmp_path, is_region_summary):
    from app import add_summary_worksheet, add_invoice_distribution_comparison_worksheet, add_our_invoice_summary_columns
    company = "Da\u011f\u0131t\u0131m B\u00f6lgesi"
    loss = "Trafo Kayb\u0131"
    energy = "Aktif Enerji T\u00fcketim (kWh)"
    records = [{company: "A", "ETSO Kodu": "123", "M\u00fc\u015fteri": "Firma", loss: 10, energy: 110}]
    path = tmp_path / "report.xlsx"
    save_to_excel(records, str(path))
    book = openpyxl.load_workbook(io.BytesIO(add_summary_worksheet(path.read_bytes(), records)))
    detail = book["Da\u011f\u0131t\u0131m\u0131n Kesti\u011fi"]
    detail_columns = {cell.value: cell.column for cell in detail[1]}
    detail.cell(2, detail_columns["ETSO Kodu"], "123")
    invoice = book.create_sheet("Fatura")
    invoice.append(["Da\u011f\u0131t\u0131m \u015eirketi", "ETSO", "M\u00fc\u015fteri", "Tarife Grubu", "Terim Tipi", "Ba\u011flant\u0131 Tipi", energy, "Da\u011f\u0131t\u0131m Bedeli (TL)", "G\u00fc\u00e7 Bedeli (TL)", "G\u00fc\u00e7 A\u015f\u0131m Bedeli (TL)", "Reaktif Bedel (TL)", "Durum", loss + " Kwh"])
    invoice.append(["A", "123", "Firma", "Ticarethane", "Tek Terim", "AG", 100, 0, 0, 0, 0, "kesin", 7])
    result = add_invoice_distribution_comparison_worksheet(book, ["Fatura"], region_summary_sheet_names={"Fatura"} if is_region_summary else set())
    comparison = book[result["reconciliation_sheet_name"]]
    columns = {cell.value: cell.column for cell in comparison[1]}
    assert comparison.cell(2, columns[loss + " Kwh"]).value == (7 if is_region_summary else "-")
    assert add_our_invoice_summary_columns(book, comparison.title)
    summary = book["\u00d6zet"]
    headers = {cell.value: cell.column for cell in summary[1]}
    detail = book['Dağıtımın Kestiği']
    detail_headers = {cell.value: cell.column_letter for cell in detail[1]}
    for metric, source in [
        ('Aktif Enerji Tüketim (kWh)', 'Toplam Aktif Enerji Tüketim (kWh)'),
        ('Dağıtım Bedeli (TL)', 'Dağıtım Bedeli (TL)'),
        ('Güç Bedeli (TL)', 'Güç Bedeli (TL)'),
        ('Güç Aşım Bedeli (TL)', 'Güç Aşım Bedeli (TL)'),
        ('Reaktif Bedel (TL)', 'Reaktif Bedel (TL)'),
        ('KDV Matrahı (TL)', 'KDV Matrahı (TL)'),
        ('KDV (TL)', 'KDV'),
        ('Toplam (TL)', 'Toplam (TL)'),
    ] + ([(loss, loss)] if is_region_summary else []):
        formula = summary.cell(2, headers[metric + ' | Dağıtım']).value
        assert 'SUMIF(' in formula
        assert f"'Dağıtımın Kestiği'!${detail_headers[source]}$2:" in formula
    assert "Aktif Enerji T0" not in headers
    if is_region_summary:
        assert headers[loss + " | Da\u011f\u0131t\u0131m"] == 5
        assert comparison.cell(2, columns[loss + " Kwh Da\u011f\u0131t\u0131m"]).value == 10
        assert "COUNTIFS" in summary.cell(2, headers[loss + " | Bizim Kesti\u011fimiz"]).value
        assert summary.cell(2, headers[loss + " | Da\u011f\u0131t\u0131m - Bizim Kesti\u011fimiz Fark"]).value.startswith("=IF(")
    else:
        assert loss + " | Da\u011f\u0131t\u0131m" not in headers
