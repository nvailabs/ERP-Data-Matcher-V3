"""Regression coverage for General Migration exporter relationship reconciliation.

Synthetic XLSX packages are generated in memory; no external fixtures needed.
"""
from io import BytesIO
from xml.etree import ElementTree as ET
from zipfile import ZipFile
from copy import copy

import pytest
from openpyxl import Workbook, load_workbook
from core.general_migration import exporter as ex

WB = 'xl/workbook.xml'
RELS = 'xl/_rels/workbook.xml.rels'
RID = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'


def rewrite(content, transform=None, remove=()):
    """Apply controlled mutations to a synthetic workbook package."""
    with ZipFile(BytesIO(content)) as source, BytesIO() as stream:
        with ZipFile(stream, 'w') as output:
            for info in source.infolist():
                if info.filename in remove:
                    continue
                data = source.read(info.filename)
                if transform is not None:
                    data = transform(info.filename, data)
                output.writestr(info, data)
        return stream.getvalue()


def xml_edit(content, path, edit):
    def transform(name, data):
        if name != path:
            return data
        root = ET.fromstring(data)
        edit(root)
        return ET.tostring(root, encoding='utf-8', xml_declaration=True)
    return rewrite(content, transform)


def part(content, path):
    with ZipFile(BytesIO(content)) as archive:
        return archive.read(path)


def relationships(content):
    with ZipFile(BytesIO(content)) as archive:
        return ex.get_workbook_relationships(archive)


def sheet_links(root):
    return [element for element in root if element.get('Type', '').endswith('/worksheet')]


def rename(content, ids):
    def update_workbook(root):
        for node in root.iter():
            if node.get(RID) in ids:
                node.set(RID, ids[node.get(RID)])
    def update_rels(root):
        for node in root:
            if node.get('Id') in ids:
                node.set('Id', ids[node.get('Id')])
    return xml_edit(xml_edit(content, WB, update_workbook), RELS, update_rels)


def serialize(workbook):
    with BytesIO() as stream:
        workbook.save(stream)
        return stream.getvalue()


def make_pair(sheet_count=1):
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = 'Import'
    worksheet.append(['Supplier', 'Legacy ID'])
    worksheet['A1'].font = copy(worksheet['A1'].font)
    worksheet.freeze_panes = 'A2'
    for index in range(1, sheet_count):
        workbook.create_sheet(f'Protected{index}').append(['Do not change', index])
    original = serialize(workbook)
    worksheet.append(['Synthetic supplier', '000125401'])
    worksheet['B2'].number_format = '@'
    generated = serialize(workbook)
    workbook.close()
    return original, generated


def assert_preserved(original, generated, output):
    assert part(output, WB) == part(original, WB)
    with ZipFile(BytesIO(generated)) as before, ZipFile(BytesIO(output)) as after:
        assert set(before.namelist()) == set(after.namelist())
        for name in before.namelist():
            if name not in (WB, RELS):
                assert before.read(name) == after.read(name), name
    refs = relationships(output)
    old = relationships(original)
    for element in ET.fromstring(part(original, WB)).iter():
        if RID in element.attrib:
            identifier = element.attrib[RID]
            assert refs[identifier] == old[identifier]
    assert sorted(refs.values()) == sorted(relationships(generated).values())
    workbook = load_workbook(BytesIO(output))
    try:
        assert workbook['Import']['A2'].value == 'Synthetic supplier'
        assert workbook['Import']['B2'].value == '000125401'
        assert workbook['Import']['B2'].data_type == 's'
        assert workbook['Import']['B2'].number_format == '@'
        assert workbook['Import'].freeze_panes == 'A2'
        for index, name in enumerate(workbook.sheetnames[1:], 1):
            assert workbook[name]['A1'].value == 'Do not change'
            assert workbook[name]['B1'].value == index
    finally:
        workbook.close()


@pytest.mark.parametrize('sheet_count', [1, 2, 4])
@pytest.mark.parametrize('id_style', ['unchanged', 'custom', 'collision'])
def test_reconcile_and_preserve(sheet_count, id_style):
    original, generated = make_pair(sheet_count)
    if id_style == 'custom':
        original = rename(original, {f'rId{i}': f'Rsynthetic{i}' for i in range(1, sheet_count + 1)})
    elif id_style == 'collision':
        # Original sheet ID collides with generated styles ID; move styles ID first.
        original = rename(original, {f'rId{sheet_count + 1}': 'RoriginalStyles', 'rId1': f'rId{sheet_count + 1}'})
    output = ex.preserve_original_workbook_xml(original, generated)
    assert_preserved(original, generated, output)


def test_swapped_sheet_ids():
    original, generated = make_pair(2)
    original = rename(original, {'rId1': 'rId2', 'rId2': 'rId1'})
    assert_preserved(original, generated, ex.preserve_original_workbook_xml(original, generated))


@pytest.mark.parametrize('target', ['worksheets/sheet1.xml', '/xl/worksheets/sheet1.xml', './worksheets/sheet1.xml'])
def test_equivalent_target_paths(target):
    original, generated = make_pair()
    original = xml_edit(original, RELS, lambda root: sheet_links(root)[0].set('Target', target))
    assert_preserved(original, generated, ex.preserve_original_workbook_xml(original, generated))


@pytest.mark.parametrize('side', ['original', 'generated'])
def test_duplicate_id_rejected(side):
    original, generated = make_pair()
    def duplicate(root):
        root[1].set('Id', root[0].get('Id'))
    if side == 'original':
        original = xml_edit(original, RELS, duplicate)
    else:
        generated = xml_edit(generated, RELS, duplicate)
    with pytest.raises(ex.GeneralMigrationExportError, match='Invalid workbook relationship identity'):
        ex.preserve_original_workbook_xml(original, generated)


@pytest.mark.parametrize('side', ['original', 'generated'])
def test_missing_id_rejected(side):
    original, generated = make_pair()
    def delete(root):
        root[0].attrib.pop('Id')
    if side == 'original':
        original = xml_edit(original, RELS, delete)
    else:
        generated = xml_edit(generated, RELS, delete)
    with pytest.raises(ex.GeneralMigrationExportError, match='Invalid workbook relationship identity'):
        ex.preserve_original_workbook_xml(original, generated)


@pytest.mark.parametrize('mutation', ['missing_link', 'wrong_type', 'wrong_target', 'external', 'ambiguous'])
def test_incompatible_generated_relationship_rejected(mutation):
    original, generated = make_pair()
    def edit(root):
        node = sheet_links(root)[0]
        if mutation == 'missing_link':
            root.remove(node)
        elif mutation == 'wrong_type':
            node.set('Type', node.get('Type').replace('/worksheet', '/styles'))
        elif mutation == 'wrong_target':
            node.set('Target', '/xl/styles.xml')
        elif mutation == 'external':
            node.set('TargetMode', 'External')
        else:
            duplicate = ET.fromstring(ET.tostring(node))
            duplicate.set('Id', 'Rambiguous')
            root.append(duplicate)
    generated = xml_edit(generated, RELS, edit)
    with pytest.raises(ex.GeneralMigrationExportError, match='Workbook relationships changed'):
        ex.preserve_original_workbook_xml(original, generated)


def test_dangling_original_reference_rejected():
    original, generated = make_pair()
    def edit(root):
        for node in root.iter():
            if RID in node.attrib:
                node.set(RID, 'Rmissing')
    original = xml_edit(original, WB, edit)
    with pytest.raises(ex.GeneralMigrationExportError, match='Workbook relationships changed'):
        ex.preserve_original_workbook_xml(original, generated)


def test_original_external_reference_rejected():
    original, generated = make_pair()
    original = xml_edit(original, RELS, lambda root: sheet_links(root)[0].set('TargetMode', 'External'))
    with pytest.raises(ex.GeneralMigrationExportError, match='Workbook relationships changed'):
        ex.preserve_original_workbook_xml(original, generated)


@pytest.mark.parametrize('missing', ['xl/worksheets/sheet1.xml', 'xl/styles.xml', 'xl/theme/theme1.xml'])
def test_missing_generated_package_target_rejected(missing):
    original, generated = make_pair()
    generated = rewrite(generated, remove=(missing,))
    with pytest.raises(ex.GeneralMigrationExportError, match='Required workbook relationship target is missing'):
        ex.preserve_original_workbook_xml(original, generated)


def test_unreferenced_external_relationship_rejected():
    original, generated = make_pair()
    def edit(root):
        for node in root:
            if node.get('Type', '').endswith('/styles'):
                node.set('TargetMode', 'External')
                node.set('Target', 'https://example.invalid/styles.xml')
    generated = xml_edit(generated, RELS, edit)
    with pytest.raises(ex.GeneralMigrationExportError, match='External workbook relationships are unsupported'):
        ex.preserve_original_workbook_xml(original, generated)


def test_two_original_ids_cannot_claim_one_generated_relationship():
    original, generated = make_pair(2)
    def edit(root):
        first, second = sheet_links(root)
        second.set('Target', first.get('Target'))
    original = xml_edit(original, RELS, edit)
    with pytest.raises(ex.GeneralMigrationExportError, match='Workbook relationships changed'):
        ex.preserve_original_workbook_xml(original, generated)


def test_size_limit_preserved(monkeypatch):
    original, generated = make_pair()
    monkeypatch.setattr(ex, 'MAX_OUTPUT_SIZE_BYTES', 1)
    with pytest.raises(ex.GeneralMigrationExportError, match='output size limit'):
        ex.preserve_original_workbook_xml(original, generated)
