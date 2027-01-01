import unittest
from compare import compare


class Versions(unittest.TestCase):
    def test_require_matched_runs(self):
        def rows(seconds):
            common = dict(suite='pricing', files={'current.xlsx':'abc'}, prompt='paired', truth={'a':'D5'},
                          score=1, calls=0, tokens=50, cached=30, seconds=4, answers={'a':'D5'}, checks={'a':True})
            return [dict(common, mode='plain'),dict(common, mode='mcp', calls=1, seconds=seconds)]
        self.assertEqual(compare(rows(4),rows(3))['metrics']['seconds']['mcp_change_pct'], -25)
        new = rows(2)
        for row in new:
            row['prompt'] = 'modified'
        self.assertRaises(ValueError, compare, rows(4), new)
        self.assertRaises(ValueError, compare, rows(4), rows(3)[:1])


if __name__ == '__main__':
    unittest.main()
