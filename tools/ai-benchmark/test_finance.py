import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
import finance


class Finance(unittest.TestCase):
    def test_require_pinned_inputs(self):
        with TemporaryDirectory() as d:
            bogus = Path(d)/'capstru.xlsx'
            bogus.write_bytes(b'changed')
            with self.assertRaises(ValueError):
                finance.verify(bogus)
        self.assertEqual(len(finance.MODELS), 3)

    def test_matched_sessions(self):
        from finance_report import summarize
        settings = dict(models=['test'], rounds=1)
        rows = [dict(model='test', repeat=1, suite=k, mode=m, files={}, prompt='same',
                     truth=dict.fromkeys('abcd',1), answers=dict.fromkeys('abcd',1),
                     tokens=100, cached=75, seconds=1, calls=1, failed_calls=0)
                for k in finance.MODELS for m in ('compact','full')]
        totals = summarize(settings,rows)['totals'][-1]
        self.assertEqual((totals['score'], totals['uncached']), (12,75))
        rows[0]['error'] = 'timeout'
        self.assertEqual(summarize(settings,rows)['pairs'],2)
        with self.assertRaises(ValueError):
            summarize(settings,rows+rows[:1])
        with self.assertRaises(ValueError):
            summarize(settings,rows[:-1])
        rows[1]['prompt'] = 'different'
        with self.assertRaises(ValueError):
            summarize(settings,rows)
