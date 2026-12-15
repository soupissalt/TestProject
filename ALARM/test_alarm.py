import unittest
from tempfile import TemporaryDirectory
from pathlib import Path
import xml.etree.ElementTree as ET
from openpyxl import Workbook, load_workbook
from ALARM import convert


class TestAlarm(unittest.TestCase):
    def setUp(self):
        self.ws = Workbook().active
        self.ws.append(["제목"])
        self.ws.append(["설명"])
        self.ws.append([None, None, "D", 66633, 0, 0, "F0000_PLC CPU Error",
                        "에러", "F0000_PLC CPU 报错", 2, "00001", "O"])

    def test_example(self):
        xml, count, *_ = convert(self.ws, 3)
        data = xml.splitlines()[2].strip() + "\n"
        self.assertEqual(count, 1)
        self.assertEqual(data, '<Alarm ALID="1" ALCD="A" SECS_SubEQ="0" ALTX="F0000_PLC CPU 报错" '
                         'NameEng="F0000_PLC CPU Error" EQAlarmID="D66633_0" DeviceAddr="D66633_0" '
                         'Description="" Available="TRUE"/>\n')

    def test_excel(self):
        for i in range(1, 16):
            self.ws.append([None, None, None, None, i, f"{i:X}", 'A  & "B"', "한국<어>",
                            "　", 1 if i >= 10 else "　", i + 1])
        for col in "CD":
            self.ws.merge_cells(f"{col}3:{col}18")
        with TemporaryDirectory() as folder:
            path = Path(folder) / "input.xlsx"
            self.ws.parent.save(path)
            wb = load_workbook(path, read_only=True, data_only=True)
            try:
                data, count, duplicates, *_ = convert(wb.active, 3)
            finally:
                wb.close()
        root = ET.fromstring(data)
        self.assertEqual((count, duplicates), (16, []))
        self.assertEqual(root[0].get("ALID"), "1")
        self.assertEqual(root[10].get("DeviceAddr"), "D66633_10")
        self.assertEqual(root[10].get("NameEng"), 'A  & "B"')
        self.assertEqual(root[10].get("ALTX"), "한국<어>")
        self.assertTrue(all(e.get("ALCD") == "C2" for e in root[1:]))

    def test_invalid(self):
        self.ws["J3"] = 5
        with self.assertRaisesRegex(ValueError, "3행.*ALCD"):
            convert(self.ws, 3)

    def test_duplicate(self):
        self.ws.append([None, None, None, 66634, 0, 0, "New", None, None, 1, 1, "O"])
        self.assertEqual(convert(self.ws, 3)[2], ["1"])
        self.ws["D4"] = 66633
        with self.assertRaisesRegex(ValueError, "주소 중복"):
            convert(self.ws, 3)

    def test_skipped_group_header(self):
        self.ws["L3"] = " x "
        self.ws["K3"] = None
        self.ws.append([None, None, None, None, 1, 1, "　", "에러", None, 1, "00020", "O"])
        self.ws.append([None] * 11 + ["X"])
        xml, count, _, warnings, _ = convert(self.ws, 3)
        alarm = ET.fromstring(xml)[0]
        self.assertEqual((count, warnings), (1, []))
        self.assertNotIn("NameEng", alarm.attrib)
        self.assertEqual(alarm.get("ALID"), "20")
        self.assertEqual(alarm.get("DeviceAddr"), "D66633_1")

    def test_translation_warning(self):
        self.ws["H3"] = "　"
        self.ws["I3"] = None
        xml, _, _, warnings, _ = convert(self.ws, 3)
        self.assertEqual(ET.fromstring(xml)[0].get("ALTX"), "")
        for label in ("3행", "G3", "H3", "I3"):
            self.assertIn(label, warnings[0])

    def test_blank_status(self):
        self.ws.append([None, None, None, None, 1, 1, "New", None, "新", 1, "00000"])
        xml, count, _, _, blanks = convert(self.ws, 3)
        self.assertEqual((count, blanks), (2, [4]))
        self.assertEqual(ET.fromstring(xml)[1].get("ALID"), "0")
        self.assertEqual(convert(self.ws, 3, include_blank=False)[1], 1)
