import unittest
import xml.etree.ElementTree as ET

from utils.xml_importer import parse_cwmoney_xml


class XmlImporterTests(unittest.TestCase):
    def test_repairs_unescaped_ampersand_without_changing_valid_entities(self):
        data = (b'<Root><Record Date="2026-01-01" Money="12" '
                b'Note="A&B &amp; C" /></Root>')
        result = parse_cwmoney_xml(data)
        self.assertEqual(len(result), 1)
        self.assertEqual(result.iloc[0]["note"], "A&B & C")

    def test_removes_invalid_control_character(self):
        data = b'<Root><Record Date="2026-01-01" Money="12" Note="A\x01B" /></Root>'
        result = parse_cwmoney_xml(data)
        self.assertEqual(result.iloc[0]["note"], "AB")

    def test_invalid_structure_still_raises(self):
        with self.assertRaises(ValueError):
            parse_cwmoney_xml(b'<Root><Record></Root>')

    def test_valid_xml_and_date_filter(self):
        data = (b'<Root><Record Date="2026-01-01" Money="12" Note="A&amp;B" />'
                b'<Record Date="2025-01-01" Money="5" /></Root>')
        result = parse_cwmoney_xml(data, year=2026)
        self.assertEqual(len(result), 1)
        self.assertEqual(result.iloc[0]["note"], "A&B")


if __name__ == "__main__":
    unittest.main()
