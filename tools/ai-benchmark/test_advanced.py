import tempfile
import unittest
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

import advanced


class Advanced(unittest.TestCase):
    def test_scale_and_references(self):
        for key in advanced.SUITES:
            with tempfile.TemporaryDirectory() as d:
                answers = advanced.prepare(key, Path(d))
                self.assertEqual(len(answers), 4)
                self.assertEqual((Path(d)/'baseline.xlsx').exists(), key == 'revision')
                with ZipFile(Path(d)/'current.xlsx') as z:
                    count = 0
                    for name in z.namelist():
                        if name.startswith('xl/worksheets/'):
                            root = ET.fromstring(z.read(name))
                            fs = root.findall('.//{*}f')
                            self.assertFalse(any(c.find('{*}v') is not None for c in root.findall('.//{*}c')
                                                 if c.find('{*}f') is not None))
                            count += len(fs)
                    if key == 'portfolio':
                        self.assertGreaterEqual(count, 100000)
                    if key == 'revision':
                        self.assertGreaterEqual(count, 10000)


if __name__ == '__main__':
    unittest.main()
