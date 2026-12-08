import unittest
from io import BytesIO
from zipfile import ZipFile
from shortlist import contains_neoid, find_in_xlsx

class MatchingTests(unittest.TestCase):
    def test_identifier_boundaries(self):
        self.assertTrue(contains_neoid('Selected: l2a6y1v3,', 'L2A6Y1V3'))
        self.assertFalse(contains_neoid('XL2A6Y1V3Z', 'L2A6Y1V3'))

    def test_excel_shared_inline_and_multiple_sheets(self):
        f = BytesIO()
        with ZipFile(f, 'w') as z:
            z.writestr('xl/workbook.xml', '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="First" r:id="r1"/><sheet name="Second" r:id="r2"/></sheets></workbook>')
            z.writestr('xl/_rels/workbook.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Target="worksheets/sheet1.xml"/><Relationship Id="r2" Target="worksheets/sheet2.xml"/></Relationships>')
            z.writestr('xl/sharedStrings.xml', '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><r><t>L2A6</t></r><r><t>Y1V3</t></r></si></sst>')
            z.writestr('xl/worksheets/sheet1.xml', '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row><c r="A1" t="s"><v>0</v></c></row></sheetData></worksheet>')
            z.writestr('xl/worksheets/sheet2.xml', '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row><c r="B2" t="inlineStr"><is><t>l2a6y1v3</t></is></c></row></sheetData></worksheet>')
        self.assertEqual(find_in_xlsx(f.getvalue(), 'L2A6Y1V3'), [{'sheet':'First','cell':'A1'}, {'sheet':'Second','cell':'B2'}])

    def test_bad_workbook_is_error(self):
        with self.assertRaises(ValueError): find_in_xlsx(b'not a workbook', 'L2A6Y1V3')

if __name__ == '__main__': unittest.main()
