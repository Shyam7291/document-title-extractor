import csv
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from pdf_dates import retain_verified_dates


class PreviousDates(unittest.TestCase):
    def test_denial_reuses_only_verified_matching_url_and_keeps_current_status(self):
        url = 'https://example.org/a.pdf'
        old = dict(url=url, pdf_created='2024-02', pdf_modified='', pdf_date_source='live',
                   pdf_dates_verified_utc='2026-01-01T00:00:00+00:00', pdf_review='created values differ')
        with TemporaryDirectory() as folder:
            path = Path(folder) / 'previous.csv'
            for attempt in range(2):
                with path.open('w', newline='') as f:
                    writer = csv.DictWriter(f, old.keys())
                    writer.writeheader()
                    writer.writerow(old)
                results = {link: dict(pdf_status='access_denied', pdf_detail='HTTP 403')
                           for link in (url, url + '?v=2')}
                retain_verified_dates(results, path, 'url')
                retained = results[url]
                self.assertEqual(retained['pdf_created'], '2024-02')
                self.assertEqual(retained['pdf_status'], 'access_denied')
                self.assertEqual(retained['pdf_date_source'], 'last_verified')
                self.assertEqual(retained['pdf_dates_verified_utc'], old['pdf_dates_verified_utc'])
                self.assertEqual(retained['pdf_review'], 'Showing previously verified dates. created values differ')
                self.assertNotIn('pdf_created', results[url + '?v=2'])
                old = dict(retained, url=url)
            fresh = {url: dict(pdf_status='no_dates')}
            retain_verified_dates(fresh, path, 'url')
            self.assertNotIn('pdf_created', fresh[url])
