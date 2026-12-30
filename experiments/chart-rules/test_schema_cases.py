import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from lxml import etree as xml

from schema_cases import C, P, RELS, TYPES, X, baseline, changes, definitions


class PackageTests(unittest.TestCase):
    def setUp(self):
        folder = TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.file = Path(folder.name) / 'column.pptx'
        self.parts = {
            '[Content_Types].xml': TYPES,
            '_rels/.rels': RELS,
            'ppt/presentation.xml': P+'presentation',
            'ppt/_rels/presentation.xml.rels': RELS,
            'ppt/slides/slide1.xml': P+'sld',
            'ppt/charts/chart1.xml': C+'chartSpace',
        }

    def read(self, parts):
        with ZipFile(self.file, 'w') as package:
            for path, name in parts.items():
                package.writestr(path, xml.tostring(xml.Element(name)))
        return baseline(self.file, {}, False)

    def test_wrong_namespace_cannot_bypass_schema_selection(self):
        self.assertEqual(self.read(self.parts)[0], 'ppt/charts/chart1.xml')
        for key, tag in self.parts.items():
            with self.subTest(key=key), self.assertRaises(ValueError):
                self.read({**self.parts, key: '{urn:wrong}'+xml.QName(tag).localname})

    def test_missing_presentation_and_slide(self):
        for key in ('ppt/presentation.xml', 'ppt/slides/slide1.xml'):
            with self.subTest(key=key), self.assertRaises(ValueError):
                self.read({k: v for k, v in self.parts.items() if k != key})


class BooleanTests(unittest.TestCase):
    def test_only_enabled_source_link_is_equivalent_to_omission(self):
        schema = xml.fromstring(f"""
            <xsd:schema xmlns:xsd="{X[1:-1]}">
              <xsd:element name="numFmt" type="CT_NumFmt"/>
              <xsd:complexType name="CT_NumFmt">
                <xsd:attribute name="sourceLinked" type="xsd:boolean"/>
              </xsd:complexType>
            </xsd:schema>
        """)
        for value in ('1', 'true', '0', 'false'):
            root = xml.Element(C+'chartSpace')
            xml.SubElement(root, C+'numFmt', sourceLinked=value)
            omissions = [same for _, _, _, op, same in changes(root, *definitions(schema)) if op == 'omit']
            self.assertEqual(omissions, [value in ('1', 'true')], value)


if __name__ == '__main__':
    unittest.main()
