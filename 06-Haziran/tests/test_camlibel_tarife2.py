from extract_and_compare import normalize_correction_lookup, resolve_column_indices


def test_camlibel_selects_tarife2_using_correction_coverage():
    ag = '12-TekTerimAGTicarethane'
    og = '07-TekTerimOGTicarethane'
    mapping = {
        'region_name': 'Çamlıbel EDAŞ',
        'tarife': 'Tarife', 'ag_og': 'Tarife', 'terim': 'Tarife',
        'tarife_index': 0, 'ag_og_index': 0, 'terim_index': 0,
        'rules': {'force_header_fields': ['tarife', 'ag_og', 'terim']},
        'category_source_values': {
            'Tarife Grubu': {normalize_correction_lookup(ag), normalize_correction_lookup('Ticarethane Tarifesi')},
            'AG OG': {normalize_correction_lookup(ag), normalize_correction_lookup(og)},
            'TERİM': {normalize_correction_lookup(ag), normalize_correction_lookup(og)},
        },
    }
    indices = resolve_column_indices(
        ['Tarife', 'Tarife2'], mapping,
        sample_rows=[('Ticarethane Tarifesi', ag), ('Ticarethane Tarifesi', og)],
    )
    assert [indices[field] for field in ('tarife', 'ag_og', 'terim')] == [1, 1, 1]
