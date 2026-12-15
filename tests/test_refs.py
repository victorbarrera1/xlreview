from xlreview.refs import (
    has_external,
    normalize,
    number_literals,
    parse_range,
    parse_ref,
    references,
    to_r1c1,
    translate,
)


def test_parse_cell_range_and_whole_columns():
    ref = parse_ref("$B$2:C5")
    assert ref is not None
    assert ref.rows() == (2, 5) and ref.cols() == (2, 3)
    assert ref.start.row_abs and ref.start.col_abs and not ref.last.row_abs
    assert parse_ref("A:A").rows() is None
    assert parse_ref("3:5").cols() is None
    assert parse_ref("Rate") is None
    assert parse_ref("A") is None


def test_parse_sheet_names_and_external_books():
    assert parse_ref("'It''s Q1'!A1").sheet == "It's Q1"
    ext = parse_ref("[1]Prices!B2")
    assert ext.external and ext.sheet == "Prices"


def test_same_formula_down_a_column_has_one_r1c1_text():
    assert to_r1c1("=B2*C2", 2, 4) == to_r1c1("=B9*C9", 9, 4) == "=RC[-2]*RC[-1]"


def test_absolute_parts_stay_absolute_in_r1c1():
    assert to_r1c1("=SUM(D$2:D6)*Inputs!$B$1", 8, 4) == "=SUM(R2C:R[-2]C)*INPUTS!R1C2"


def test_normalize_ignores_spaces_and_case_outside_strings():
    assert normalize('=sum( a1, "a b" )') == '=SUM(A1,"a b")'
    assert normalize("='my sheet'!a1") == "='my sheet'!A1"


def test_translate_follows_an_inserted_row():
    rows = {"S": {1: 1, 2: 2, 3: 4, 4: 5, 5: 6, 6: 7}}
    assert translate("=SUM(B2:B5)+B6", "S", rows) == "=SUM(B2:B6)+B7"


def test_translate_shrinks_a_range_over_a_deleted_row():
    rows = {"S": {1: 1, 2: 2, 4: 3, 5: 4}}
    assert translate("=SUM(B2:B5)", "S", rows) == "=SUM(B2:B4)"


def test_translate_reports_a_deleted_single_cell():
    assert translate("=B3*2", "S", {"S": {1: 1, 2: 2}}) is None


def test_translate_uses_the_other_sheets_rows_and_renames():
    rows = {"S": {1: 1}, "Old one": {3: 5}}
    assert translate("='Old one'!A3+1", "S", rows, {"Old one": "New"}) == "=New!A5+1"


def test_translate_leaves_names_and_external_links_alone():
    assert translate("=Rate*[1]Ext!A1", "S", {"S": {}}) == "=Rate*[1]Ext!A1"


def test_references_literals_and_external_links():
    refs = references("=SUM(A1:B2)+Rate+[1]Ext!A1")
    assert len(refs) == 2 and refs[1].external
    assert number_literals("=C2*1.19+0") == [1.19, 0.0]
    assert has_external("=[1]Ext!A1") and not has_external("=A1")


def test_parse_range():
    assert parse_range("Sales!B2:D9") == ("Sales", (2, 2, 9, 4))
    assert parse_range("C3") == (None, (3, 3, 3, 3))
