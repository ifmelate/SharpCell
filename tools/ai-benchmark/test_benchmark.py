import unittest
import tempfile
from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree as ET
import benchmark as b


class Checks(unittest.TestCase):
    def test_scoring(self):
        self.assertTrue(b.correct(1.00000001, 1))
        self.assertFalse(b.correct(True, 1))
        self.assertFalse(b.correct('1', 1))
        self.assertFalse(b.correct(float('nan'), 1))
        self.assertTrue(b.correct(['B2', 'A1'], ['A1', 'B2']))
        self.assertFalse(b.correct(['A1', 'A1'], ['A1', 'B2']))
        self.assertFalse(b.correct(None, '#NUM!'))

    def test_blind_inputs(self):
        self.assertEqual(len(b.SUITES), 6)
        for suite in b.SUITES:
            with tempfile.TemporaryDirectory() as d:
                truth = b.prepare(suite, Path(d))
                self.assertEqual(len(truth), 4)
                self.assertNotIn('expected', b.prompt(suite))
                for book in Path(d).glob('*.xlsx'):
                    with ZipFile(book) as z:
                        for f in z.namelist():
                            if f.startswith('xl/worksheets/sheet') and f.endswith('.xml'):
                                for cell in ET.fromstring(z.read(f)).findall('.//{*}c'):
                                    if cell.find('{*}f') is not None:
                                        self.assertIsNone(cell.find('{*}v'))

    def test_identical_inputs_and_no_oracle_files(self):
        for suite in b.SUITES:
            with tempfile.TemporaryDirectory() as left, tempfile.TemporaryDirectory() as right:
                self.assertEqual(b.prepare(suite, Path(left)), b.prepare(suite, Path(right)))
                files = {f.name for f in Path(left).iterdir()}
                self.assertEqual(files, {'current.xlsx', 'baseline.xlsx'} if suite == 'pricing' else {'current.xlsx'})
                for name in files:
                    self.assertEqual((Path(left)/name).read_bytes(), (Path(right)/name).read_bytes())

    def test_metrics(self):
        events = [{'type':'item.completed','item':{'type':'mcp_tool_call','server':'sharpcell','status':'completed'}},
                  {'type':'item.completed','item':{'type':'agent_message','text':'{"a":3}'}},
                  {'type':'turn.completed','usage':{'input_tokens':100,'cached_input_tokens':80,'output_tokens':20}}]
        metrics = b.parse(events)
        self.assertEqual(metrics['tokens'], 120)
        self.assertEqual(metrics['calls'], 1)
        self.assertEqual(metrics['answers'], {'a':3})
        self.assertRaises(ValueError, b.parse, events[:-1])
        self.assertEqual(b.parse([events[0],dict(events[1], item={'type':'agent_message','text':'invalid'}),events[-1]])['answers'], {})


    def test_pairs(self):
        import report
        row = dict(suite='pricing', mode='plain', files={'current.xlsx':'abc'}, prompt='paired', truth={'a':'D5'},
                   score=1, calls=0, tokens=50, cached=30, seconds=4, answers={'a':'D5'}, checks={'a':True})
        partner = dict(row, mode='mcp', calls=1, seconds=3)
        summary = report.summarize([row, partner])
        self.assertEqual(summary['mcp']['noncached'], 20)
        self.assertEqual(summary['plain']['score'], 1)
        self.assertEqual(summary['both'], 1)
        self.assertEqual(report.summarize([row])['pairs'], 0)
        self.assertEqual(report.summarize([row,dict(partner,error='timeout')])['pairs'], 0)
        self.assertRaises(ValueError, report.summarize, [row,dict(partner, files={})])
        self.assertRaises(ValueError, report.summarize, [row,row])


if __name__ == '__main__':
    unittest.main()
